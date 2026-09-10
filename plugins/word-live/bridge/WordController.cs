using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    internal object Execute(BridgeCommand command) =>
        ComExecution.ExecuteOnce(command.Action, () => ExecuteOnce(command));

    private static object ExecuteOnce(BridgeCommand command)
    {
        object? applicationObject = null;
        object? documentObject = null;

        try
        {
            try
            {
                applicationObject = ComExecution.Connect(() => NativeWord.GetRunningApplication());
            }
            catch (COMException error)
            {
                throw new InvalidOperationException(
                    "Nie można połączyć się z otwartym Wordem. Otwórz dokument w klasycznej aplikacji Microsoft Word i spróbuj ponownie.",
                    error);
            }
            dynamic application = applicationObject;

            if (command.Action == "list_documents")
            {
                return ListDocuments(application, command.Args);
            }

            documentObject = ResolveDocument(application, command.Args);

            dynamic document = documentObject;
            return command.Action switch
            {
                "status" => Status(document),
                "get_text" => GetText(document, command.Args),
                "replace_document" => ReplaceDocument(document, command.Args),
                "replace_selection" => ReplaceSelection(document, command.Args),
                "insert_text" => InsertText(document, command.Args),
                "find_text" => FindText(document, command.Args),
                "replace_text" => ReplaceText(document, command.Args),
                "insert_python_code" => InsertPythonCode(document, command.Args),
                "insert_equation" => InsertEquation(document, command.Args),
                "list_equations" => ListEquations(document, command.Args),
                "get_equation" => GetEquation(document, command.Args),
                "replace_equation" => ReplaceEquation(document, command.Args),
                "delete_equation" => DeleteEquation(document, command.Args),
                "get_formatting" => GetFormatting(document, command.Args),
                "get_page_layout" => GetPageLayout(document, command.Args),
                "clear_formatting" => ClearFormatting(document, command.Args),
                "format_text" => FormatText(document, command.Args),
                "format_paragraphs" => FormatParagraphs(document, command.Args),
                "apply_style" => ApplyStyle(document, command.Args),
                "set_page_layout" => SetPageLayout(document, command.Args),
                "set_columns" => SetColumns(document, command.Args),
                "list_visuals" => ListVisuals(document, command.Args),
                "insert_image" => InsertImage(document, command.Args),
                "update_visual" => UpdateVisual(document, command.Args),
                "delete_visual" => DeleteVisual(document, command.Args),
                "insert_chart" => InsertChart(document, command.Args),
                "get_chart" => GetChart(document, command.Args),
                "update_chart" => UpdateChart(document, command.Args),
                "list_captions" => ListCaptions(document, command.Args),
                "insert_caption" => InsertCaption(document, command.Args),
                "list_tables_of_figures" => ListTablesOfFigures(document, command.Args),
                "insert_table_of_figures" => InsertTableOfFigures(document, command.Args),
                "update_tables_of_figures" => UpdateTablesOfFigures(document, command.Args),
                "insert_caption_cross_reference" => InsertCaptionCrossReference(document, command.Args),
                "apply_academic_format" => ApplyAcademicFormat(document, command.Args),
                "get_pages" => GetPages(document, command.Args),
                "insert_break" => InsertBreak(document, command.Args),
                "list_tables_of_contents" => ListTablesOfContents(document, command.Args),
                "insert_table_of_contents" => InsertTableOfContents(document, command.Args),
                "update_tables_of_contents" => UpdateTablesOfContents(document, command.Args),
                "set_page_numbers" => SetPageNumbers(document, command.Args),
                "list_comments" => ListComments(document, command.Args),
                "get_comment" => GetComment(document, command.Args),
                "insert_comment" => InsertComment(document, command.Args),
                "add_comment_reply" => AddCommentReply(document, command.Args),
                "update_comment" => UpdateComment(document, command.Args),
                "delete_comment" => DeleteComment(document, command.Args),
                "get_language_review_guide" => GetLanguageReviewGuide(document),
                "get_proofing_errors" => GetProofingErrors(document, command.Args),
                "create_language_audit" => CreateLanguageAudit(document, command.Args),
                "list_language_audits" => ListLanguageAudits(document, command.Args),
                "apply_language_fixes" => ApplyLanguageFixes(document, command.Args),
                "clear_language_audit" => ClearLanguageAudit(document, command.Args),
                "list_footnotes" => ListFootnotes(document, command.Args),
                "insert_footnote" => InsertFootnote(document, command.Args),
                "audit_polish_nonbreaking_spaces" => AuditPolishNonbreakingSpaces(document, command.Args),
                "audit_polish_line_end_orphans" => AuditPolishLineEndOrphans(document, command.Args),
                "fix_polish_line_end_orphans" => FixPolishLineEndOrphans(document, command.Args),
                "list_tables" => ListTables(document, command.Args),
                "get_table" => GetTableData(document, command.Args),
                "insert_table" => InsertTable(document, command.Args),
                "set_table_cell" => SetTableCell(document, command.Args),
                "set_table_data" => SetTableData(document, command.Args),
                "change_table_structure" => ChangeTableStructure(document, command.Args),
                "format_table" => FormatTable(document, command.Args),
                "save" => Save(document, "save"),
                _ => throw new ArgumentException($"Nieznana operacja Word Live: {command.Action}"),
            };
        }
        finally
        {
            ReleaseCom(documentObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object ListDocuments(dynamic application, JsonElement args)
    {
        var page = ReadObjectPage(args);
        object? documentsObject = null;
        object? activeDocumentObject = null;
        var results = new List<object>();
        string? activePath = null;
        string? activeName = null;

        try
        {
            try
            {
                activeDocumentObject = application.ActiveDocument;
                if (activeDocumentObject is not null)
                {
                    dynamic activeDocument = activeDocumentObject;
                    activeName = (string)activeDocument.Name;
                    activePath = SafeDocumentPath(activeDocument);
                }
            }
            catch (COMException)
            {
                // Word can be running with no active document.
            }

            documentsObject = application.Documents;
            dynamic documents = documentsObject;
            var count = (int)documents.Count;
            foreach (var index in page.Indexes(count))
            {
                object? documentObject = null;
                try
                {
                    documentObject = documents.Item(index);
                    dynamic document = documentObject;
                    var name = (string)document.Name;
                    var path = SafeDocumentPath(document);
                    results.Add(new
                    {
                        document = name,
                        path,
                        saved = (bool)document.Saved,
                        active = string.Equals(path, activePath, StringComparison.OrdinalIgnoreCase) &&
                                 string.Equals(name, activeName, StringComparison.OrdinalIgnoreCase),
                    });
                }
                finally
                {
                    ReleaseCom(documentObject);
                }
            }

            return new
            {
                connected = true,
                count,
                offset = page.Offset, returned = results.Count,
                truncated = page.HasMore(count), nextOffset = page.NextOffset(count),
                documents = results,
            };
        }
        finally
        {
            ReleaseCom(activeDocumentObject);
            ReleaseCom(documentsObject);
        }
    }

    private static object ResolveDocument(dynamic application, JsonElement args)
    {
        var requested = GetOptionalDocumentName(args);
        if (requested is null)
        {
            try
            {
                var active = (object?)application.ActiveDocument;
                return active ?? throw new InvalidOperationException("Word jest uruchomiony, ale nie ma aktywnego dokumentu.");
            }
            catch (COMException error)
            {
                throw new InvalidOperationException("Word jest uruchomiony, ale nie ma aktywnego dokumentu.", error);
            }
        }

        object? documentsObject = null;
        var documentObjects = new List<object?>();
        var descriptors = new List<OpenDocumentInfo>();
        try
        {
            documentsObject = application.Documents;
            dynamic documents = documentsObject;
            var count = (int)documents.Count;
            for (var index = 1; index <= count; index++)
            {
                object? documentObject = documents.Item(index);
                documentObjects.Add(documentObject);
                dynamic document = documentObject;
                descriptors.Add(new OpenDocumentInfo((string)document.Name, SafeDocumentPath(document)));
            }

            var selectedIndex = DocumentSelector.ResolveIndex(descriptors, requested);
            var selected = documentObjects[selectedIndex] ??
                           throw new InvalidOperationException("Nie można uzyskać wybranego dokumentu Worda.");
            documentObjects[selectedIndex] = null;
            return selected;
        }
        finally
        {
            foreach (var documentObject in documentObjects)
            {
                ReleaseCom(documentObject);
            }
            ReleaseCom(documentsObject);
        }
    }

    private static object Status(dynamic document)
    {
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var text = (string)content.Text;
            return new
            {
                connected = true,
                document = (string)document.Name,
                path = SafeDocumentPath(document),
                saved = (bool)document.Saved,
                characters = VisibleLength(text),
            };
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static object GetText(dynamic document, JsonElement args)
    {
        var scope = GetOptionalString(args, "scope", "document");
        object? rangeObject = null;
        object? selectionObject = null;
        try
        {
            var offset = GetOptionalInteger(args, "offset", 0, 0, int.MaxValue);
            var maxCharacters = GetOptionalNullableInteger(args, "maxCharacters", 1, 100_000);
            var paged = args.TryGetProperty("offset", out _) || maxCharacters.HasValue;
            if (scope == "selection")
            {
                selectionObject = GetDocumentSelection(document);
                dynamic selection = selectionObject;
                rangeObject = selection.Range;
            }
            else if (scope == "document")
            {
                rangeObject = document.Content;
            }
            else
            {
                throw new ArgumentException("scope musi mieć wartość document albo selection.");
            }

            dynamic selectedRange = rangeObject;
            var scopeStart = (int)selectedRange.Start;
            var scopeEnd = (int)selectedRange.End;
            var totalCharacters = scopeEnd - scopeStart;
            var start = scopeStart + Math.Min(offset, totalCharacters);
            var end = start + Math.Min(maxCharacters ?? int.MaxValue, scopeEnd - start);
            selectedRange.SetRange(start, end);
            var text = Convert.ToString(selectedRange.Text) ?? string.Empty;
            if (paged && text.Length > 0)
            {
                if (char.IsLowSurrogate(text[0]))
                    throw new ArgumentException("offset przecina znak Unicode. Użyj nextOffset z poprzedniego odczytu.");
                if (char.IsHighSurrogate(text[text.Length - 1]) && end < scopeEnd)
                {
                    // Keep UTF-16 pairs intact. A one-position request may need two positions.
                    end += end - start == 1 ? 1 : -1;
                    selectedRange.SetRange(start, end);
                    text = Convert.ToString(selectedRange.Text) ?? string.Empty;
                }
            }
            if (paged)
            {
                // Preserve every native character: stripping a paragraph at a page boundary loses text.
                return new
                {
                    document = (string)document.Name, scope, text,
                    characters = text.Length, offset, start, end, scopeStart, scopeEnd,
                    totalCharacters, truncated = end < scopeEnd,
                    nextOffset = end < scopeEnd ? (int?)(end - scopeStart) : null,
                };
            }
            return new
            {
                document = (string)document.Name,
                scope,
                text = StripFinalParagraph(text),
                characters = VisibleLength(text),
            };
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ReplaceDocument(dynamic document, JsonElement args)
    {
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        var preserveFormatting = GetOptionalBoolean(args, "preserveFormatting", false);
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            content.Text = text;
            if (!preserveFormatting)
            {
                ReleaseCom(contentObject);
                contentObject = document.Content;
                content = contentObject;
                ResetRangeFormattingCore(content, resetToNormal: true);
            }
        }
        finally
        {
            ReleaseCom(contentObject);
        }

        return FinishEdit(document, args, "replace_document", new { characters = text.Length, preserveFormatting });
    }

    private static object ReplaceSelection(dynamic document, JsonElement args)
    {
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        object? selectionObject = null;
        object? rangeObject = null;
        try
        {
            selectionObject = GetDocumentSelection(document);
            dynamic selection = selectionObject;
            rangeObject = selection.Range;
            dynamic range = rangeObject;
            range.Text = text;
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }

        return FinishEdit(document, args, "replace_selection", new { characters = text.Length });
    }

    private static object InsertText(dynamic document, JsonElement args)
    {
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        var location = GetOptionalString(args, "location", "end");
        object? rangeObject = null;
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            int position;
            if (location == "start")
            {
                position = 0;
            }
            else if (location == "end")
            {
                position = Math.Max(0, (int)content.End - 1);
            }
            else
            {
                throw new ArgumentException("location musi mieć wartość start albo end.");
            }

            rangeObject = document.Range(position, position);
            dynamic range = rangeObject;
            range.Text = text;
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(contentObject);
        }

        return FinishEdit(document, args, "insert_text", new { location, characters = text.Length });
    }

    private static object ReplaceText(dynamic document, JsonElement args)
    {
        return ReplaceTextSafely(document, args);
    }

    private static object InsertPythonCode(dynamic document, JsonElement args)
    {
        var code = NormalizeForWord(GetRequiredString(args, "code"));
        var target = GetOptionalString(args, "target", "end");
        object? targetRangeObject = null;
        object? selectionObject = null;
        object? contentObject = null;
        var codeStart = 0;

        try
        {
            switch (target)
            {
                case "document":
                    contentObject = document.Content;
                    ((dynamic)contentObject).Text = code;
                    codeStart = 0;
                    break;

                case "selection":
                    selectionObject = GetDocumentSelection(document);
                    dynamic selection = selectionObject;
                    targetRangeObject = selection.Range;
                    dynamic selectedRange = targetRangeObject;
                    codeStart = (int)selectedRange.Start;
                    selectedRange.Text = code;
                    break;

                case "end":
                    contentObject = document.Content;
                    dynamic content = contentObject;
                    var currentText = (string)content.Text;
                    var insertionPoint = Math.Max(0, (int)content.End - 1);
                    var hasExistingText = StripFinalParagraph(currentText).Length > 0;
                    var prefix = hasExistingText ? "\r" : string.Empty;
                    targetRangeObject = document.Range(insertionPoint, insertionPoint);
                    ((dynamic)targetRangeObject).Text = prefix + code;
                    codeStart = insertionPoint + prefix.Length;
                    break;

                default:
                    throw new ArgumentException("target musi mieć wartość document, selection albo end.");
            }
        }
        finally
        {
            ReleaseCom(targetRangeObject);
            ReleaseCom(selectionObject);
            ReleaseCom(contentObject);
        }

        var spans = PythonSyntax.Analyze(code);
        string? codeBookmark = null;
        object? codeRangeObject = null;
        try
        {
            codeRangeObject = document.Range(codeStart, codeStart + code.Length);
            dynamic codeRange = codeRangeObject;
            codeRange.Font.Name = "Consolas";
            codeRange.Font.Size = 10;
            codeRange.Font.Color = PythonSyntax.DefaultColor;
            codeRange.Font.Bold = 0;
            codeRange.Font.Italic = 0;
            codeRange.Shading.BackgroundPatternColor = PythonSyntax.BackgroundColor;
            codeRange.ParagraphFormat.SpaceBefore = 3f;
            codeRange.ParagraphFormat.SpaceAfter = 6f;
            codeRange.ParagraphFormat.KeepTogether = -1;

            foreach (var span in spans)
            {
                object? tokenRangeObject = null;
                try
                {
                    tokenRangeObject = document.Range(codeStart + span.Start, codeStart + span.End);
                    dynamic tokenRange = tokenRangeObject;
                    tokenRange.Font.Color = span.Color;
                    tokenRange.Font.Bold = span.Bold ? -1 : 0;
                    tokenRange.Font.Italic = span.Italic ? -1 : 0;
                }
                finally
                {
                    ReleaseCom(tokenRangeObject);
                }
            }

            codeBookmark = AddWordLiveCodeBookmark((object)document, codeRangeObject);
        }
        finally
        {
            ReleaseCom(codeRangeObject);
        }

        return FinishEdit(document, args, "insert_python_code", new
        {
            target,
            characters = code.Length,
            syntaxSpans = spans.Count,
            font = "Consolas 10 pt",
            codeBookmark,
            protectedFromAcademicFormatting = true,
        });
    }

    private static object Save(dynamic document, string action)
    {
        document.Save();
        return new
        {
            document = (string)document.Name,
            action,
            saved = (bool)document.Saved,
        };
    }

    private static object FinishEdit(dynamic document, JsonElement args, string action, object details)
    {
        var shouldSave = GetOptionalBoolean(args, "save", true);
        if (shouldSave)
        {
            document.Save();
        }

        return new
        {
            document = (string)document.Name,
            action,
            saved = (bool)document.Saved,
            details,
        };
    }

    private static object GetDocumentSelection(dynamic document)
    {
        object? windowObject = null;
        try
        {
            windowObject = document.ActiveWindow;
            dynamic window = windowObject;
            return (object)window.Selection;
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(
                $"Dokument {(string)document.Name} nie ma dostępnego zaznaczenia w oknie Worda.",
                error);
        }
        finally
        {
            ReleaseCom(windowObject);
        }
    }

    private static string GetRequiredString(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value) || value.ValueKind != JsonValueKind.String)
        {
            throw new ArgumentException($"Brak wymaganego pola tekstowego: {name}.");
        }
        return value.GetString() ?? string.Empty;
    }

    private static string GetOptionalString(JsonElement args, string name, string fallback)
    {
        if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String)
        {
            return value.GetString() ?? fallback;
        }
        return fallback;
    }

    private static string? GetOptionalDocumentName(JsonElement args)
    {
        if (args.ValueKind != JsonValueKind.Object ||
            !args.TryGetProperty("document", out var value) ||
            value.ValueKind != JsonValueKind.String)
        {
            return null;
        }

        var requested = value.GetString()?.Trim();
        return string.IsNullOrWhiteSpace(requested) ? null : requested;
    }

    private static bool GetOptionalBoolean(JsonElement args, string name, bool fallback)
    {
        if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty(name, out var value) &&
            (value.ValueKind == JsonValueKind.True || value.ValueKind == JsonValueKind.False))
        {
            return value.GetBoolean();
        }
        return fallback;
    }

    private static string NormalizeForWord(string text)
    {
        return text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\n', '\r');
    }

    private static string StripFinalParagraph(string text)
    {
        return text.EndsWith('\r') ? text[..^1] : text;
    }

    private static int VisibleLength(string text) => StripFinalParagraph(text).Length;

    private static string SafeDocumentPath(dynamic document)
    {
        try { return (string)document.FullName; }
        catch { return (string)document.Name; }
    }

    private static void ReleaseCom(object? value)
    {
        if (value is null || !Marshal.IsComObject(value)) return;
        try { Marshal.FinalReleaseComObject(value); } catch { }
    }
}

internal sealed record OpenDocumentInfo(string Name, string Path);

internal static class DocumentSelector
{
    internal static int ResolveIndex(IReadOnlyList<OpenDocumentInfo> documents, string query)
    {
        if (documents.Count == 0)
        {
            throw new InvalidOperationException("Word jest uruchomiony, ale nie ma otwartych dokumentów.");
        }

        var requested = query.Trim().Trim('"');
        var requestedStem = FileNameWithoutExtension(requested);
        var scores = new int[documents.Count];
        var bestScore = 0;

        for (var index = 0; index < documents.Count; index++)
        {
            var document = documents[index];
            var score = 0;
            if (string.Equals(document.Path, requested, StringComparison.OrdinalIgnoreCase))
            {
                score = 300;
            }
            else if (string.Equals(document.Name, requested, StringComparison.OrdinalIgnoreCase))
            {
                score = 200;
            }
            else if (string.Equals(FileNameWithoutExtension(document.Name), requestedStem, StringComparison.OrdinalIgnoreCase) &&
                     string.Equals(requested, requestedStem, StringComparison.OrdinalIgnoreCase))
            {
                score = 100;
            }

            scores[index] = score;
            bestScore = Math.Max(bestScore, score);
        }

        if (bestScore == 0)
        {
            throw new InvalidOperationException(
                $"Nie znaleziono otwartego dokumentu „{query}”. Otwarte dokumenty: {AvailableDocuments(documents)}.");
        }

        var matches = Enumerable.Range(0, documents.Count)
            .Where(index => scores[index] == bestScore)
            .ToArray();
        if (matches.Length != 1)
        {
            var matchingNames = string.Join(", ", matches.Select(index => documents[index].Name));
            throw new InvalidOperationException(
                $"Nazwa „{query}” pasuje do kilku otwartych dokumentów: {matchingNames}. Podaj pełną nazwę z rozszerzeniem albo ścieżkę.");
        }

        return matches[0];
    }

    private static string FileNameWithoutExtension(string value)
    {
        try { return Path.GetFileNameWithoutExtension(value); }
        catch { return value; }
    }

    private static string AvailableDocuments(IEnumerable<OpenDocumentInfo> documents)
    {
        return string.Join(", ", documents.Select(document => document.Name));
    }
}

internal static class NativeWord
{
    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int CLSIDFromProgID(string progId, out Guid clsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object? value);

    internal static object GetRunningApplication()
    {
        var result = CLSIDFromProgID("Word.Application", out var clsid);
        if (result < 0) Marshal.ThrowExceptionForHR(result);
        result = GetActiveObject(ref clsid, IntPtr.Zero, out var application);
        if (result < 0) Marshal.ThrowExceptionForHR(result);
        if (application is null) throw new COMException("Word.Application nie jest dostępny.");
        return application;
    }
}
