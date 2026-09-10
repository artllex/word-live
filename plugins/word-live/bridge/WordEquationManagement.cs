using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private static bool RunEquationManagementSelfTest()
    {
        var snapshots = new[]
        {
            new EquationSnapshot(
                1, 100, 110, 5, "𝐸 = 𝑚𝑐²", 95, 125, "𝐸 = 𝑚𝑐² E=mc^2 (1)", "", "E=mc^2 (1)",
                "mixed-paragraph", null, null, null, null, null, false, null),
            new EquationSnapshot(
                2, 150, 160, 5, "𝐸 ≠ 𝑚𝑐²", 145, 165, "𝐸 ≠ 𝑚𝑐²", "", "",
                "numbered-table-1x3", 1, 140, 170, 1, 3, true, "1"),
        };

        using var selectDocument = JsonDocument.Parse(
            "{\"page\":5,\"containsText\":\"E≠mc2\",\"expectedStart\":150}");
        var selected = ResolveEquationSnapshot(snapshots, selectDocument.RootElement);
        using var autoDocument = JsonDocument.Parse("{\"targetScope\":\"auto\"}");
        var automaticTarget = ResolveEquationTarget(selected, autoDocument.RootElement);
        using var paragraphDocument = JsonDocument.Parse("{\"targetScope\":\"paragraph\"}");
        var paragraphTarget = ResolveEquationTarget(snapshots[0], paragraphDocument.RootElement);

        var ambiguityRejected = false;
        try
        {
            using var ambiguousDocument = JsonDocument.Parse("{\"page\":5}");
            ResolveEquationSnapshot(snapshots, ambiguousDocument.RootElement);
        }
        catch (InvalidOperationException)
        {
            ambiguityRejected = true;
        }

        var staleRangeRejected = false;
        try
        {
            using var staleDocument = JsonDocument.Parse("{\"equation\":1,\"expectedStart\":99}");
            ResolveEquationSnapshot(snapshots, staleDocument.RootElement);
        }
        catch (InvalidOperationException)
        {
            staleRangeRejected = true;
        }

        return selected.Equation == 2 &&
               automaticTarget.Scope == "numbered-block" &&
               automaticTarget.TableNumber == 1 &&
               paragraphTarget.Scope == "paragraph" &&
               paragraphTarget.Start == 95 &&
               ambiguityRejected &&
               staleRangeRejected;
    }

    private static EquationRequest ReadEquationRequest(JsonElement args)
    {
        var formula = GetRequiredString(args, "formula").Trim();
        if (formula.Length == 0) throw new ArgumentException("formula nie może być pusta.");
        if (formula.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
        {
            formula = Regex.Replace(formula, @"\s+", " ").Trim();
        }

        var requestedFormat = GetOptionalString(args, "format", "latex").Trim().ToLowerInvariant();
        EquationLinearization linearization;
        switch (requestedFormat)
        {
            case "latex":
                linearization = LatexEquationConverter.Convert(formula);
                break;
            case "unicode-math":
            case "word-linear":
                linearization = new EquationLinearization(
                    LatexEquationConverter.StripMathDelimiters(formula),
                    Array.Empty<string>());
                break;
            default:
                throw new ArgumentException("format musi mieć wartość latex, unicode-math albo word-linear.");
        }

        if (string.IsNullOrWhiteSpace(linearization.LinearText))
        {
            throw new ArgumentException("Po konwersji wzór jest pusty.");
        }
        return new EquationRequest(formula, requestedFormat, linearization);
    }

    private static object ListEquations(dynamic document, JsonElement args)
    {
        WordPerformance.Repaginate(document);
        var page = GetOptionalNullableInteger(args, "page", 1, int.MaxValue);
        var maxEquations = GetOptionalInteger(args, "maxEquations", 200, 1, 2_000);
        var offset = GetOptionalInteger(args, "offset", 0, 0, int.MaxValue);
        object? equationsObject = null;
        int totalEquations;
        try
        {
            equationsObject = document.OMaths;
            totalEquations = (int)((dynamic)equationsObject).Count;
        }
        finally { ReleaseCom(equationsObject); }
        // Read only requested indexes without a page filter; mutations keep full snapshots.
        var snapshots = ReadEquationSnapshots((object)document,
            page.HasValue ? 0 : offset, page.HasValue ? int.MaxValue : maxEquations);
        var matches = snapshots
            .Where(item => !page.HasValue || item.Page == page.Value)
            .Skip(page.HasValue ? offset : 0)
            .Take(maxEquations)
            .ToArray();
        var totalMatches = page.HasValue ? snapshots.Count(item => item.Page == page.Value) : totalEquations;

        return new
        {
            document = (string)document.Name,
            saved = (bool)document.Saved,
            totalEquations,
            count = matches.Length,
            totalMatches,
            offset,
            truncated = totalMatches - Math.Min(offset, totalMatches) > matches.Length,
            nextOffset = totalMatches - Math.Min(offset, totalMatches) > matches.Length
                ? (int?)(offset + matches.Length) : null,
            page,
            equations = matches,
        };
    }

    private static object GetEquation(dynamic document, JsonElement args)
    {
        WordPerformance.Repaginate(document);
        var snapshots = ReadEquationSnapshots((object)document);
        var equation = ResolveEquationSnapshot(snapshots, args);
        return new
        {
            document = (string)document.Name,
            saved = (bool)document.Saved,
            totalEquations = snapshots.Count,
            equation,
        };
    }

    private static object ReplaceEquation(dynamic document, JsonElement args)
    {
        var request = ReadEquationRequest(args);
        var requestedLayout = GetOptionalString(args, "layout", "numbered").Trim().ToLowerInvariant();
        var layout = NormalizeEquationLayout(requestedLayout);
        var professional = GetOptionalBoolean(args, "professional", true);
        var shouldSave = GetOptionalBoolean(args, "save", true);
        WordPerformance.Repaginate(document);
        var beforePages = GetDocumentPageCount((object)document, includeFootnotes: true);
        var beforeEquations = ReadEquationSnapshots((object)document);
        var selected = ResolveEquationSnapshot(beforeEquations, args);
        var target = ResolveEquationTarget(selected, args);

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? insertionRangeObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: zastąpienie równania");
            undoRecordStarted = true;

            changesApplied = true;
            var insertionPosition = DeleteEquationTarget((object)document, target);
            insertionRangeObject = CreateEquationRangeAt((object)document, insertionPosition);
            var numberFont = ReadEquationNumberFont(insertionRangeObject);
            var insertion = layout == "inline"
                ? InsertInlineEquation(
                    (object)document,
                    insertionRangeObject,
                    request.Linearization.LinearText,
                    professional)
                : InsertNumberedEquation(
                    (object)document,
                    insertionRangeObject,
                    request.Linearization.LinearText,
                    professional,
                    numberFont);

            VerifyProfessionalEquation(
                (object)document,
                insertion,
                request.Linearization,
                professional);

            UpdateEquationSequenceFields((object)document);
            WordPerformance.Repaginate(document);
            var afterPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            var afterEquations = ReadEquationSnapshots((object)document);
            var removedEquations = beforeEquations.Count + 1 - afterEquations.Count;
            if (removedEquations < 1)
            {
                throw new InvalidOperationException(
                    "Kontrola końcowa nie potwierdziła usunięcia wskazanego równania.");
            }
            var inserted = FindInsertedEquation(afterEquations, insertion);

            CommitVerifiedEdit(document, undoRecordObject, ref undoRecordStarted, shouldSave);

            return new
            {
                document = (string)document.Name,
                action = "replace_equation",
                saved = (bool)document.Saved,
                details = new
                {
                    selected,
                    replacedScope = target.Scope,
                    removedEquations,
                    inserted,
                    layout,
                    requestedLayout,
                    sourceFormat = request.SourceFormat,
                    nativeFormat = "Office Math (OMath/OMML)",
                    wordLinearFormat = "UnicodeMath",
                    professional,
                    source = request.Source,
                    linearText = request.Linearization.LinearText,
                    conversionFeatures = request.Linearization.Features,
                    automaticNumbering = insertion.AutomaticNumbering,
                    sequenceIdentifier = insertion.AutomaticNumbering ? "EQU" : null,
                    equationNumber = insertion.EquationNumber,
                    pagesBefore = beforePages,
                    pagesAfter = afterPages,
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
            if (changesApplied)
            {
                try { document.Undo(1); }
                catch { }
            }
            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie zastąpić istniejącego równania. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(insertionRangeObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object DeleteEquation(dynamic document, JsonElement args)
    {
        var shouldSave = GetOptionalBoolean(args, "save", true);
        WordPerformance.Repaginate(document);
        var beforePages = GetDocumentPageCount((object)document, includeFootnotes: true);
        var beforeEquations = ReadEquationSnapshots((object)document);
        var selected = ResolveEquationSnapshot(beforeEquations, args);
        var target = ResolveEquationTarget(selected, args);

        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: usunięcie równania");
            undoRecordStarted = true;

            changesApplied = true;
            DeleteEquationTarget((object)document, target);
            UpdateEquationSequenceFields((object)document);
            WordPerformance.Repaginate(document);
            var afterPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            var afterEquations = ReadEquationSnapshots((object)document);
            var removedEquations = beforeEquations.Count - afterEquations.Count;
            if (removedEquations < 1)
            {
                throw new InvalidOperationException(
                    "Kontrola końcowa nie potwierdziła usunięcia wskazanego równania.");
            }

            CommitVerifiedEdit(document, undoRecordObject, ref undoRecordStarted, shouldSave);

            return new
            {
                document = (string)document.Name,
                action = "delete_equation",
                saved = (bool)document.Saved,
                details = new
                {
                    deleted = selected,
                    deletedScope = target.Scope,
                    removedEquations,
                    remainingEquations = afterEquations.Count,
                    pagesBefore = beforePages,
                    pagesAfter = afterPages,
                    sequenceFieldsUpdated = true,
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
            if (changesApplied)
            {
                try { document.Undo(1); }
                catch { }
            }
            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie usunąć istniejącego równania. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static IReadOnlyList<EquationSnapshot> ReadEquationSnapshots(
        object documentObject, int offset = 0, int maxEquations = int.MaxValue)
    {
        dynamic document = documentObject;
        var results = new List<EquationSnapshot>();
        var totalPages = GetDocumentPageCount(documentObject, includeFootnotes: true);
        object? equationsObject = null;
        try
        {
            equationsObject = document.OMaths;
            dynamic equations = equationsObject;
            var equationCount = (int)equations.Count;
            var skipped = Math.Min(offset, equationCount);
            var endIndex = skipped + Math.Min(maxEquations, equationCount - skipped);
            for (var index = skipped + 1; index <= endIndex; index++)
            {
                object? equationObject = null;
                object? equationRangeObject = null;
                object? paragraphsObject = null;
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                object? prefixRangeObject = null;
                object? suffixRangeObject = null;
                try
                {
                    equationObject = equations.Item(index);
                    equationRangeObject = ((dynamic)equationObject).Range;
                    dynamic equationRange = equationRangeObject;
                    var start = (int)equationRange.Start;
                    var end = (int)equationRange.End;
                    var equationText = CleanEquationText(Convert.ToString(equationRange.Text) ?? string.Empty);

                    paragraphsObject = equationRange.Paragraphs;
                    paragraphObject = ((dynamic)paragraphsObject).Item(1);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    dynamic paragraphRange = paragraphRangeObject;
                    var paragraphStart = (int)paragraphRange.Start;
                    var paragraphEnd = (int)paragraphRange.End;
                    var paragraphText = CleanEquationText(Convert.ToString(paragraphRange.Text) ?? string.Empty);
                    var prefixEnd = Math.Clamp(start, paragraphStart, paragraphEnd);
                    var suffixStart = Math.Clamp(end, paragraphStart, paragraphEnd);
                    prefixRangeObject = document.Range(paragraphStart, prefixEnd);
                    suffixRangeObject = document.Range(suffixStart, paragraphEnd);
                    var prefixText = CleanEquationText(Convert.ToString(((dynamic)prefixRangeObject).Text) ?? string.Empty);
                    var suffixText = CleanEquationText(Convert.ToString(((dynamic)suffixRangeObject).Text) ?? string.Empty);
                    var table = FindContainingEquationTable(documentObject, start, end);
                    var container = table is not null
                        ? table.AutomaticNumbering && table.Rows == 1 && table.Columns == 3
                            ? "numbered-table-1x3"
                            : "table"
                        : prefixText.Length == 0 && suffixText.Length == 0
                            ? "standalone-paragraph"
                            : "mixed-paragraph";

                    results.Add(new EquationSnapshot(
                        index,
                        start,
                        end,
                        FindPageForPosition(documentObject, start, totalPages),
                        equationText,
                        paragraphStart,
                        paragraphEnd,
                        paragraphText,
                        prefixText,
                        suffixText,
                        container,
                        table?.TableNumber,
                        table?.Start,
                        table?.End,
                        table?.Rows,
                        table?.Columns,
                        table?.AutomaticNumbering ?? false,
                        table?.EquationNumber));
                }
                finally
                {
                    ReleaseCom(suffixRangeObject);
                    ReleaseCom(prefixRangeObject);
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                    ReleaseCom(paragraphsObject);
                    ReleaseCom(equationRangeObject);
                    ReleaseCom(equationObject);
                }
            }
        }
        finally
        {
            ReleaseCom(equationsObject);
        }
        return results;
    }

    private static EquationTableInfo? FindContainingEquationTable(
        object documentObject,
        int equationStart,
        int equationEnd)
    {
        object? tablesObject = null;
        EquationTableInfo? best = null;
        try
        {
            tablesObject = ((dynamic)documentObject).Tables;
            dynamic tables = tablesObject;
            for (var index = 1; index <= (int)tables.Count; index++)
            {
                object? tableObject = null;
                object? tableRangeObject = null;
                try
                {
                    tableObject = tables.Item(index);
                    tableRangeObject = ((dynamic)tableObject).Range;
                    dynamic tableRange = tableRangeObject;
                    var start = (int)tableRange.Start;
                    var end = (int)tableRange.End;
                    if (start > equationStart || end < equationEnd) continue;
                    var candidate = ReadEquationTableInfo(tableObject, index, start, end);
                    if (best is null || candidate.End - candidate.Start < best.End - best.Start)
                    {
                        best = candidate;
                    }
                }
                finally
                {
                    ReleaseCom(tableRangeObject);
                    ReleaseCom(tableObject);
                }
            }
            return best;
        }
        finally
        {
            ReleaseCom(tablesObject);
        }
    }

    private static EquationTableInfo ReadEquationTableInfo(
        object tableObject,
        int tableNumber,
        int start,
        int end)
    {
        object? rowsObject = null;
        object? columnsObject = null;
        object? rangeObject = null;
        object? fieldsObject = null;
        try
        {
            int? rows = null;
            int? columns = null;
            try
            {
                rowsObject = ((dynamic)tableObject).Rows;
                rows = (int)((dynamic)rowsObject).Count;
            }
            catch (COMException)
            {
                // Irregular tables can deny access to a rectangular row collection.
            }
            try
            {
                columnsObject = ((dynamic)tableObject).Columns;
                columns = (int)((dynamic)columnsObject).Count;
            }
            catch (COMException)
            {
                // Irregular tables can deny access to a rectangular column collection.
            }
            rangeObject = ((dynamic)tableObject).Range;
            fieldsObject = ((dynamic)rangeObject).Fields;
            dynamic fields = fieldsObject;
            for (var index = 1; index <= (int)fields.Count; index++)
            {
                object? fieldObject = null;
                object? codeRangeObject = null;
                object? resultRangeObject = null;
                try
                {
                    fieldObject = fields.Item(index);
                    codeRangeObject = ((dynamic)fieldObject).Code;
                    var code = Convert.ToString(((dynamic)codeRangeObject).Text) ?? string.Empty;
                    if (!IsEquationSequenceCode(code)) continue;
                    resultRangeObject = ((dynamic)fieldObject).Result;
                    var number = CleanEquationText(
                        Convert.ToString(((dynamic)resultRangeObject).Text) ?? string.Empty);
                    return new EquationTableInfo(tableNumber, start, end, rows, columns, true, number);
                }
                finally
                {
                    ReleaseCom(resultRangeObject);
                    ReleaseCom(codeRangeObject);
                    ReleaseCom(fieldObject);
                }
            }
            return new EquationTableInfo(tableNumber, start, end, rows, columns, false, null);
        }
        finally
        {
            ReleaseCom(fieldsObject);
            ReleaseCom(rangeObject);
            ReleaseCom(columnsObject);
            ReleaseCom(rowsObject);
        }
    }

    private static EquationSnapshot ResolveEquationSnapshot(
        IReadOnlyList<EquationSnapshot> snapshots,
        JsonElement args)
    {
        if (snapshots.Count == 0)
        {
            throw new InvalidOperationException("Dokument nie zawiera natywnych obiektów równań Worda.");
        }

        var equationIndex = GetOptionalNullableInteger(args, "equation", 1, int.MaxValue);
        var page = GetOptionalNullableInteger(args, "page", 1, int.MaxValue);
        var characterPosition = GetOptionalNullableInteger(args, "characterPosition", 0, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var containsText = GetOptionalNullableString(args, "containsText")?.Trim();
        var matchCase = GetOptionalBoolean(args, "matchCase", false);
        var hasOccurrence = args.ValueKind == JsonValueKind.Object && args.TryGetProperty("occurrence", out _);
        var occurrence = GetOptionalInteger(args, "occurrence", 1, 1, 10_000);
        var hasSelector = equationIndex.HasValue || page.HasValue || characterPosition.HasValue ||
                          !string.IsNullOrWhiteSpace(containsText);
        if (!hasSelector)
        {
            throw new ArgumentException(
                "Podaj equation z word_list_equations albo selektor page, characterPosition lub containsText.");
        }

        IEnumerable<EquationSnapshot> matches = snapshots;
        if (equationIndex.HasValue) matches = matches.Where(item => item.Equation == equationIndex.Value);
        if (page.HasValue) matches = matches.Where(item => item.Page == page.Value);
        if (characterPosition.HasValue)
        {
            matches = matches.Where(item =>
                characterPosition.Value >= item.Start && characterPosition.Value <= item.End);
        }
        if (!string.IsNullOrWhiteSpace(containsText))
        {
            var needle = NormalizeEquationSearchText(containsText, matchCase);
            matches = matches.Where(item =>
                NormalizeEquationSearchText(item.Text, matchCase).Contains(needle, StringComparison.Ordinal));
        }

        var candidates = matches.ToArray();
        if (candidates.Length == 0)
        {
            throw new InvalidOperationException("Nie znaleziono równania odpowiadającego podanym selektorom.");
        }
        if (candidates.Length > 1 && !hasOccurrence && !equationIndex.HasValue)
        {
            throw new InvalidOperationException(
                $"Selektor pasuje do {candidates.Length} równań. Podaj occurrence albo indeks equation z word_list_equations.");
        }
        if (occurrence > candidates.Length)
        {
            throw new InvalidOperationException(
                $"Znaleziono tylko {candidates.Length} pasujących równań; occurrence={occurrence} nie istnieje.");
        }

        var selected = candidates[occurrence - 1];
        if (expectedStart.HasValue && selected.Start != expectedStart.Value)
        {
            throw new InvalidOperationException(
                $"Zakres równania zmienił się od ostatniego odczytu: oczekiwano {expectedStart.Value}, jest {selected.Start}. Ponownie wywołaj word_list_equations.");
        }
        return selected;
    }

    private static EquationTarget ResolveEquationTarget(EquationSnapshot equation, JsonElement args)
    {
        var requested = GetOptionalString(args, "targetScope", "auto").Trim().ToLowerInvariant();
        var scope = requested switch
        {
            "auto" => equation.AutomaticNumbering && equation.TableNumber.HasValue
                ? "numbered-block"
                : "equation",
            "equation" or "paragraph" or "numbered-block" => requested,
            _ => throw new ArgumentException(
                "targetScope musi mieć wartość auto, equation, paragraph albo numbered-block."),
        };

        if (scope == "numbered-block")
        {
            if (!equation.TableNumber.HasValue || !equation.TableStart.HasValue || !equation.TableEnd.HasValue)
            {
                throw new InvalidOperationException(
                    "Wybrane równanie nie znajduje się w tabeli, więc targetScope=numbered-block jest niedostępny.");
            }
            return new EquationTarget(
                scope,
                equation.TableStart.Value,
                equation.TableEnd.Value,
                equation.TableNumber.Value);
        }

        if (scope == "paragraph")
        {
            if (equation.TableNumber.HasValue)
            {
                throw new InvalidOperationException(
                    "Nie usuwaj akapitu wewnątrz komórki tabeli. Użyj targetScope=numbered-block albo equation.");
            }
            return new EquationTarget(scope, equation.ParagraphStart, equation.ParagraphEnd, null);
        }
        return new EquationTarget(scope, equation.Start, equation.End, null);
    }

    private static int DeleteEquationTarget(object documentObject, EquationTarget target)
    {
        dynamic document = documentObject;
        object? targetObject = null;
        object? targetRangeObject = null;
        try
        {
            if (target.Scope == "numbered-block")
            {
                targetObject = GetTableObject(document, target.TableNumber!.Value);
                ((dynamic)targetObject).Delete();
                return target.Start;
            }

            targetRangeObject = document.Range(target.Start, target.End);
            ((dynamic)targetRangeObject).Delete();
            return target.Start;
        }
        finally
        {
            ReleaseCom(targetRangeObject);
            ReleaseCom(targetObject);
        }
    }

    private static object CreateEquationRangeAt(object documentObject, int requestedPosition)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            var maximum = Math.Max(0, (int)((dynamic)contentObject).End - 1);
            var position = Math.Clamp(requestedPosition, 0, maximum);
            return (object)document.Range(position, position);
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static EquationSnapshot FindInsertedEquation(
        IReadOnlyList<EquationSnapshot> snapshots,
        EquationInsertionResult insertion)
    {
        var exact = snapshots.FirstOrDefault(item =>
            item.Start == insertion.Start ||
            (item.Start <= insertion.Start && item.End >= insertion.Start));
        return exact ?? snapshots
            .OrderBy(item => Math.Abs((long)item.Start - insertion.Start))
            .First();
    }

    private static string CleanEquationText(string value)
    {
        var cleaned = value
            .Replace('\a', ' ')
            .Replace('\r', ' ')
            .Replace('\v', ' ')
            .Replace('\f', ' ')
            .Replace('\n', ' ');
        return Regex.Replace(cleaned, @"\s+", " ").Trim();
    }

    private static string NormalizeEquationSearchText(string value, bool matchCase)
    {
        var normalized = value.Normalize(NormalizationForm.FormKC);
        var builder = new StringBuilder(normalized.Length);
        foreach (var character in normalized)
        {
            if (!char.IsWhiteSpace(character) && !char.IsControl(character)) builder.Append(character);
        }
        var result = builder.ToString();
        return matchCase ? result : result.ToLowerInvariant();
    }
}

internal sealed record EquationRequest(
    string Source,
    string SourceFormat,
    EquationLinearization Linearization);

internal sealed record EquationSnapshot(
    int Equation,
    int Start,
    int End,
    int Page,
    string Text,
    int ParagraphStart,
    int ParagraphEnd,
    string ParagraphText,
    string PrefixText,
    string SuffixText,
    string Container,
    int? TableNumber,
    int? TableStart,
    int? TableEnd,
    int? TableRows,
    int? TableColumns,
    bool AutomaticNumbering,
    string? EquationNumber);

internal sealed record EquationTableInfo(
    int TableNumber,
    int Start,
    int End,
    int? Rows,
    int? Columns,
    bool AutomaticNumbering,
    string? EquationNumber);

internal sealed record EquationTarget(
    string Scope,
    int Start,
    int End,
    int? TableNumber);
