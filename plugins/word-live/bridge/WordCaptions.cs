using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdCaptionPositionAbove = 0;
    private const int WdCaptionPositionBelow = 1;
    private const int WdReferenceEntireCaption = 2;
    private const int WdReferenceOnlyLabelAndNumber = 3;
    private const int WdReferenceOnlyCaptionText = 4;
    private const int WdReferencePageNumber = 7;
    private static readonly Regex CaptionSequencePattern = new(
        @"^\s*SEQ\s+(?<label>[^\s\\]+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    internal static bool RunCaptionSelfTest()
    {
        return CaptionPositionId("above") == WdCaptionPositionAbove &&
               CaptionPositionId("below") == WdCaptionPositionBelow &&
               CaptionChapterSeparatorId("period") == 1 &&
               CrossReferenceKindId("label-number") == WdReferenceOnlyLabelAndNumber &&
               CrossReferenceItemId(12) == "12" &&
               CaptionSequencePattern.IsMatch(" SEQ Rysunek \\* ARABIC ");
    }

    private static object ListCaptions(dynamic document, JsonElement args)
    {
        var paging = ReadObjectPage(args);
        WordPerformance.Repaginate(document);
        var captions = ReadCaptions((object)document);
        var totalPages = GetDocumentPageCount((object)document, true);
        return new
        {
            document = (string)document.Name,
            count = captions.Count,
            offset = paging.Offset, returned = paging.Returned(captions.Count),
            truncated = paging.HasMore(captions.Count), nextOffset = paging.NextOffset(captions.Count),
            captions = captions.Select((caption, index) => new
            {
                caption = index + 1,
                caption.Label,
                caption.Number,
                caption.Text,
                caption.Start,
                caption.End,
                page = FindPageForPosition((object)document, caption.Start, totalPages),
            }).Skip(paging.Offset).Take(paging.Limit).ToArray(),
        };
    }

    private static object InsertCaption(dynamic document, JsonElement args)
    {
        var targetType = GetOptionalString(args, "targetType", "visual").Trim().ToLowerInvariant();
        var target = GetRequiredInteger(args, "target", 1, int.MaxValue);
        var title = GetRequiredString(args, "title").Trim();
        if (title.Length == 0) throw new ArgumentException("title nie może być pusty.");
        var labelArgument = GetOptionalNullableString(args, "label");
        var positionArgument = GetOptionalNullableString(args, "position");
        var includeChapterNumber = GetOptionalBoolean(args, "includeChapterNumber", false);
        var chapterHeadingLevel = GetOptionalInteger(args, "chapterHeadingLevel", 1, 1, 9);
        var chapterSeparator = GetOptionalString(args, "chapterSeparator", "period");
        var fontName = GetOptionalString(args, "fontName", "Times New Roman");
        var fontSize = GetOptionalNullableDouble(args, "fontSize", 6, 24) ?? 10;
        var alignmentArgument = GetOptionalNullableString(args, "alignment");
        var source = GetOptionalNullableString(args, "sourceText");
        var sourcePrefix = GetOptionalString(args, "sourcePrefix", "Źródło: ");
        var shouldSave = GetOptionalBoolean(args, "save", true);

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? targetObject = null;
        object? targetRangeObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            string defaultLabel;
            string defaultPosition;
            string defaultAlignment;
            int targetStart;
            if (targetType == "visual")
            {
                var locator = ResolveVisual((object)document, target, null);
                targetObject = GetVisualObject((object)document, locator);
                targetRangeObject = locator.Collection == "inline"
                    ? ((dynamic)targetObject).Range
                    : ((dynamic)targetObject).Anchor;
                defaultLabel = locator.Kind == "chart" ? "Wykres" : "Rysunek";
                defaultPosition = "below";
                defaultAlignment = "center";
                targetStart = locator.Start;
            }
            else if (targetType == "table")
            {
                object? tablesObject = null;
                try
                {
                    tablesObject = document.Tables;
                    dynamic tables = tablesObject;
                    if (target > (int)tables.Count)
                        throw new ArgumentOutOfRangeException(nameof(target), $"Dokument zawiera {(int)tables.Count} tabel.");
                    targetObject = tables.Item(target);
                    targetRangeObject = ((dynamic)targetObject).Range;
                    defaultLabel = "Tabela";
                    defaultPosition = "above";
                    defaultAlignment = "center";
                    targetStart = (int)((dynamic)targetRangeObject).Start;
                }
                finally { ReleaseCom(tablesObject); }
            }
            else
            {
                throw new ArgumentException("targetType musi mieć wartość visual albo table.");
            }

            var label = labelArgument ?? defaultLabel;
            var position = positionArgument ?? defaultPosition;
            var alignment = alignmentArgument ?? defaultAlignment;
            _ = CaptionPositionId(position);
            _ = AlignmentId(alignment);

            applicationObject = document.Application;
            EnsureCaptionLabel(applicationObject, label, includeChapterNumber, chapterHeadingLevel, chapterSeparator);
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: podpis akademicki");
            undoStarted = true;
            changed = true;

            var titleSuffix = $". {title}";
            ((dynamic)targetRangeObject).InsertCaption(
                label,
                titleSuffix,
                Type.Missing,
                CaptionPositionId(position),
                false);
            document.Fields.Update();
            WordPerformance.Repaginate(document);

            var caption = ReadCaptions((object)document)
                .Where(item => string.Equals(item.Label, label, StringComparison.OrdinalIgnoreCase))
                .OrderBy(item => Math.Abs(item.Start - targetStart))
                .FirstOrDefault() ?? throw new InvalidOperationException("Word nie utworzył weryfikowalnego pola podpisu.");
            FormatAcademicCaption(
                (object)document,
                caption,
                position,
                alignment,
                fontName,
                fontSize,
                targetRangeObject,
                source,
                sourcePrefix);

            document.Fields.Update();
            WordPerformance.Repaginate(document);
            var verifiedCaption = ReadCaptions((object)document)
                .FirstOrDefault(item => item.Start == caption.Start ||
                    (string.Equals(item.Label, label, StringComparison.OrdinalIgnoreCase) && item.Text.Contains(title, StringComparison.Ordinal)))
                ?? throw new InvalidOperationException("Kontrola końcowa podpisu nie powiodła się.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "insert_caption",
                saved = (bool)document.Saved,
                details = new
                {
                    targetType,
                    target,
                    label,
                    number = verifiedCaption.Number,
                    text = verifiedCaption.Text,
                    verifiedCaption.Start,
                    verifiedCaption.End,
                    position,
                    alignment,
                    fontName,
                    fontSize,
                    includeChapterNumber,
                    chapterHeadingLevel = includeChapterNumber ? chapterHeadingLevel : (int?)null,
                    chapterSeparator = includeChapterNumber ? chapterSeparator : null,
                    sourceTextInserted = source is not null,
                    nativeAutomaticNumbering = true,
                    verified = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            RollBackVisualEdit(document, undoRecordObject, ref undoStarted, changed);
            throw new InvalidOperationException("Nie udało się bezpiecznie utworzyć podpisu. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(targetRangeObject);
            ReleaseCom(targetObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object InsertTableOfFigures(dynamic document, JsonElement args)
    {
        var label = GetOptionalString(args, "label", "Rysunek").Trim();
        var includeLabel = GetOptionalBoolean(args, "includeLabel", true);
        var includePageNumbers = GetOptionalBoolean(args, "includePageNumbers", true);
        var useHyperlinks = GetOptionalBoolean(args, "useHyperlinks", true);
        object? insertionRangeObject = null;
        object? selectionObject = null;
        object? tablesObject = null;
        object? tableObject = null;
        try
        {
            insertionRangeObject = GetInsertionPoint(
                (object)document,
                args,
                "selection",
                out selectionObject,
                out var location,
                out var position);
            ((dynamic)insertionRangeObject).Collapse(1);
            tablesObject = document.TablesOfFigures;
            tableObject = ((dynamic)tablesObject).Add(
                (dynamic)insertionRangeObject,
                label,
                includeLabel,
                false,
                1,
                9,
                false,
                string.Empty,
                true,
                includePageNumbers,
                string.Empty,
                useHyperlinks,
                true);
            ((dynamic)tableObject).Update();
            ((dynamic)tableObject).UpdatePageNumbers();
            WordPerformance.Repaginate(document);
            return FinishEdit(document, args, "insert_table_of_figures", new
            {
                label,
                location,
                position,
                includeLabel,
                includePageNumbers,
                useHyperlinks,
                tablesOfFigures = (int)((dynamic)tablesObject).Count,
                nativeField = true,
            });
        }
        finally
        {
            ReleaseCom(tableObject);
            ReleaseCom(tablesObject);
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object ListTablesOfFigures(dynamic document, JsonElement args)
    {
        var paging = ReadObjectPage(args);
        object? tablesObject = null;
        var items = new List<object>();
        try
        {
            WordPerformance.Repaginate(document);
            var totalPages = GetDocumentPageCount((object)document, true);
            tablesObject = document.TablesOfFigures;
            dynamic tables = tablesObject;
            var count = (int)tables.Count;
            foreach (var index in paging.Indexes(count))
            {
                object? tableObject = null;
                object? rangeObject = null;
                try
                {
                    tableObject = tables.Item(index);
                    dynamic table = tableObject;
                    rangeObject = table.Range;
                    dynamic range = rangeObject;
                    string? label = null;
                    try { label = Convert.ToString(table.Caption); } catch (COMException) { }
                    var start = (int)range.Start;
                    items.Add(new
                    {
                        table = index,
                        label,
                        start,
                        end = (int)range.End,
                        page = FindPageForPosition((object)document, start, totalPages),
                        text = NormalizePageText(Convert.ToString(range.Text) ?? string.Empty).Trim(),
                    });
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(tableObject);
                }
            }
            return new { document = (string)document.Name, count, tablesOfFigures = items,
                offset = paging.Offset, returned = items.Count,
                truncated = paging.HasMore(count), nextOffset = paging.NextOffset(count) };
        }
        finally { ReleaseCom(tablesObject); }
    }

    private static object UpdateTablesOfFigures(dynamic document, JsonElement args)
    {
        var tableIndex = GetOptionalNullableInteger(args, "table", 1, int.MaxValue);
        object? tablesObject = null;
        try
        {
            tablesObject = document.TablesOfFigures;
            dynamic tables = tablesObject;
            var count = (int)tables.Count;
            if (count == 0) throw new InvalidOperationException("Dokument nie zawiera spisu ilustracji.");
            if (tableIndex.HasValue && tableIndex.Value > count)
                throw new ArgumentOutOfRangeException("table", $"Dokument zawiera {count} spisów ilustracji.");
            var first = tableIndex ?? 1;
            var last = tableIndex ?? count;
            for (var index = first; index <= last; index++)
            {
                object? tableObject = null;
                try
                {
                    tableObject = tables.Item(index);
                    ((dynamic)tableObject).Update();
                    ((dynamic)tableObject).UpdatePageNumbers();
                }
                finally { ReleaseCom(tableObject); }
            }
            WordPerformance.Repaginate(document);
            return FinishEdit(document, args, "update_tables_of_figures", new { updated = last - first + 1 });
        }
        finally { ReleaseCom(tablesObject); }
    }

    private static object InsertCaptionCrossReference(dynamic document, JsonElement args)
    {
        var label = GetOptionalString(args, "label", "Rysunek").Trim();
        var item = GetRequiredInteger(args, "item", 1, int.MaxValue);
        var kind = GetOptionalString(args, "kind", "label-number").Trim().ToLowerInvariant();
        var hyperlink = GetOptionalBoolean(args, "hyperlink", true);
        var includePosition = GetOptionalBoolean(args, "includePosition", false);
        object? rangeObject = null;
        object? selectionObject = null;
        try
        {
            rangeObject = GetInsertionPoint(
                (object)document,
                args,
                "selection",
                out selectionObject,
                out var location,
                out var position);
            ((dynamic)rangeObject).Collapse(1);
            var items = (Array)document.GetCrossReferenceItems(label);
            if (item > items.Length) throw new ArgumentOutOfRangeException(nameof(item), $"Etykieta {label} ma {items.Length} elementów.");
            var fieldsBefore = (int)document.Fields.Count;
            // For caption labels Word expects the one-based item identifier used by
            // the Cross-reference dialog ("1", "2", ...), not the display text
            // returned from GetCrossReferenceItems.
            var referenceItem = CrossReferenceItemId(item);
            ((dynamic)rangeObject).InsertCrossReference(
                label,
                CrossReferenceKindId(kind),
                referenceItem,
                hyperlink,
                includePosition,
                false,
                string.Empty);
            document.Fields.Update();
            WordPerformance.Repaginate(document);
            var fieldsAfter = (int)document.Fields.Count;
            if (fieldsAfter <= fieldsBefore)
                throw new InvalidOperationException("Word nie utworzył natywnego pola odsyłacza.");
            return FinishEdit(document, args, "insert_caption_cross_reference", new
            {
                label,
                item,
                kind,
                location,
                position,
                hyperlink,
                includePosition,
                nativeField = true,
                verified = true,
                fieldsAdded = fieldsAfter - fieldsBefore,
            });
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(selectionObject);
        }
    }

    private static IReadOnlyList<CaptionInfo> ReadCaptions(object documentObject)
    {
        dynamic document = documentObject;
        object? fieldsObject = null;
        var captions = new List<CaptionInfo>();
        try
        {
            fieldsObject = document.Fields;
            dynamic fields = fieldsObject;
            for (var index = 1; index <= (int)fields.Count; index++)
            {
                object? fieldObject = null;
                object? codeObject = null;
                object? resultObject = null;
                object? paragraphsObject = null;
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                try
                {
                    fieldObject = fields.Item(index);
                    codeObject = ((dynamic)fieldObject).Code;
                    var code = Convert.ToString(((dynamic)codeObject).Text) ?? string.Empty;
                    var match = CaptionSequencePattern.Match(code);
                    if (!match.Success || string.Equals(match.Groups["label"].Value, "EQU", StringComparison.OrdinalIgnoreCase)) continue;
                    resultObject = ((dynamic)fieldObject).Result;
                    dynamic result = resultObject;
                    paragraphsObject = result.Paragraphs;
                    if ((int)((dynamic)paragraphsObject).Count == 0) continue;
                    paragraphObject = ((dynamic)paragraphsObject).Item(1);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    dynamic paragraphRange = paragraphRangeObject;
                    captions.Add(new CaptionInfo(
                        match.Groups["label"].Value,
                        (Convert.ToString(result.Text) ?? string.Empty).Trim(),
                        NormalizePageText(Convert.ToString(paragraphRange.Text) ?? string.Empty).Trim(),
                        (int)paragraphRange.Start,
                        (int)paragraphRange.End));
                }
                finally
                {
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                    ReleaseCom(paragraphsObject);
                    ReleaseCom(resultObject);
                    ReleaseCom(codeObject);
                    ReleaseCom(fieldObject);
                }
            }
            return captions.OrderBy(item => item.Start).ToArray();
        }
        finally { ReleaseCom(fieldsObject); }
    }

    private static void EnsureCaptionLabel(
        object applicationObject,
        string label,
        bool includeChapterNumber,
        int chapterHeadingLevel,
        string separator)
    {
        dynamic application = applicationObject;
        object? labelsObject = null;
        object? labelObject = null;
        try
        {
            labelsObject = application.CaptionLabels;
            dynamic labels = labelsObject;
            try { labelObject = labels.Item(label); }
            catch (COMException) { labelObject = labels.Add(label); }
            dynamic captionLabel = labelObject;
            captionLabel.IncludeChapterNumber = includeChapterNumber;
            captionLabel.NumberStyle = 0;
            if (includeChapterNumber)
            {
                captionLabel.ChapterStyleLevel = chapterHeadingLevel;
                captionLabel.Separator = CaptionChapterSeparatorId(separator);
            }
        }
        finally
        {
            ReleaseCom(labelObject);
            ReleaseCom(labelsObject);
        }
    }

    private static void FormatAcademicCaption(
        object documentObject,
        CaptionInfo caption,
        string position,
        string alignment,
        string fontName,
        double fontSize,
        object targetRangeObject,
        string? source,
        string sourcePrefix)
    {
        dynamic document = documentObject;
        object? captionRangeObject = null;
        object? sourceRangeObject = null;
        try
        {
            captionRangeObject = document.Range(caption.Start, caption.End);
            dynamic captionRange = captionRangeObject;
            captionRange.Style = BuiltInStyleId("caption");
            ApplyFontFamily(captionRange.Font, fontName);
            captionRange.Font.Size = (float)fontSize;
            captionRange.ParagraphFormat.Alignment = AlignmentId(alignment);
            captionRange.ParagraphFormat.LineSpacingRule = 0;
            captionRange.ParagraphFormat.FirstLineIndent = 0f;
            captionRange.ParagraphFormat.SpaceBefore = 3f;
            captionRange.ParagraphFormat.SpaceAfter = source is null ? 6f : 0f;
            captionRange.ParagraphFormat.KeepTogether = -1;
            if (position == "above") captionRange.ParagraphFormat.KeepWithNext = -1;
            else ((dynamic)targetRangeObject).ParagraphFormat.KeepWithNext = -1;

            if (source is not null)
            {
                var insertAt = Math.Max(caption.Start, caption.End - 1);
                sourceRangeObject = document.Range(insertAt, insertAt);
                ((dynamic)sourceRangeObject).InsertAfter($"\r{sourcePrefix}{source}");
                var sourceStart = insertAt + 1;
                sourceRangeObject = ReplaceComObject(
                    sourceRangeObject,
                    document.Range(sourceStart, sourceStart + sourcePrefix.Length + source.Length));
                dynamic sourceRange = sourceRangeObject;
                ApplyFontFamily(sourceRange.Font, fontName);
                sourceRange.Font.Size = (float)fontSize;
                sourceRange.ParagraphFormat.Alignment = AlignmentId(alignment);
                sourceRange.ParagraphFormat.LineSpacingRule = 0;
                sourceRange.ParagraphFormat.FirstLineIndent = 0f;
                sourceRange.ParagraphFormat.SpaceBefore = 0f;
                sourceRange.ParagraphFormat.SpaceAfter = 6f;
                sourceRange.ParagraphFormat.KeepTogether = -1;
            }
        }
        finally
        {
            ReleaseCom(sourceRangeObject);
            ReleaseCom(captionRangeObject);
        }
    }

    private static int CaptionPositionId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "above" => WdCaptionPositionAbove,
        "below" => WdCaptionPositionBelow,
        _ => throw new ArgumentException("position musi mieć wartość above albo below."),
    };

    private static int CaptionChapterSeparatorId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "hyphen" => 0,
        "period" => 1,
        "colon" => 2,
        "em-dash" => 3,
        "en-dash" => 4,
        _ => throw new ArgumentException("chapterSeparator musi mieć wartość hyphen, period, colon, em-dash albo en-dash."),
    };

    private static int CrossReferenceKindId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "entire-caption" => WdReferenceEntireCaption,
        "label-number" => WdReferenceOnlyLabelAndNumber,
        "caption-text" => WdReferenceOnlyCaptionText,
        "page-number" => WdReferencePageNumber,
        _ => throw new ArgumentException("kind musi mieć wartość entire-caption, label-number, caption-text albo page-number."),
    };

    private static string CrossReferenceItemId(int item) =>
        item.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private sealed record CaptionInfo(string Label, string Number, string Text, int Start, int End);
}
