using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int MaxTextColumns = 12;

    private sealed record ColumnLayout(
        int Count,
        bool? EqualWidth,
        bool? LineBetween,
        double? SpacingCm,
        IReadOnlyList<double?> WidthsCm,
        IReadOnlyList<double?> SpaceAfterCm);

    private static object GetPageLayout(dynamic document, JsonElement args)
    {
        object? sectionsObject = null;
        var results = new List<object>();
        try
        {
            WordPerformance.Repaginate(document);
            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            var sectionCount = (int)sections.Count;
            var startSection = GetOptionalNullableInteger(args, "startSection", 1, 10_000);
            var endSection = GetOptionalNullableInteger(args, "endSection", 1, 10_000);
            var selected = ResolveSectionSelection(sectionCount, startSection, endSection);

            for (var index = selected.Start; index <= selected.End; index++)
            {
                object? sectionObject = null;
                object? sectionRangeObject = null;
                object? pageSetupObject = null;
                try
                {
                    sectionObject = sections.Item(index);
                    dynamic section = sectionObject;
                    sectionRangeObject = section.Range;
                    dynamic sectionRange = sectionRangeObject;
                    pageSetupObject = section.PageSetup;
                    dynamic pageSetup = pageSetupObject;
                    var start = (int)sectionRange.Start;
                    var end = (int)sectionRange.End;

                    results.Add(new
                    {
                        section = index,
                        start,
                        end,
                        startPage = TryGetPhysicalPage(document, start, Math.Min(end, start + 1)),
                        endPage = TryGetPhysicalPage(document, Math.Max(start, end - 1), end),
                        paperSize = PaperSizeName(SafeFormattingInteger(pageSetup.PaperSize)),
                        orientation = OrientationName(SafeFormattingInteger(pageSetup.Orientation)),
                        pageWidthCm = PointsToCm(SafeFormattingNumber(pageSetup.PageWidth, 0, 3168)),
                        pageHeightCm = PointsToCm(SafeFormattingNumber(pageSetup.PageHeight, 0, 3168)),
                        marginsCm = new
                        {
                            top = PointsToCm(SafeFormattingNumber(pageSetup.TopMargin, 0, 1584)),
                            bottom = PointsToCm(SafeFormattingNumber(pageSetup.BottomMargin, 0, 1584)),
                            left = PointsToCm(SafeFormattingNumber(pageSetup.LeftMargin, 0, 1584)),
                            right = PointsToCm(SafeFormattingNumber(pageSetup.RightMargin, 0, 1584)),
                            gutter = PointsToCm(SafeFormattingNumber(pageSetup.Gutter, 0, 1584)),
                        },
                        headerDistanceCm = PointsToCm(SafeFormattingNumber(pageSetup.HeaderDistance, 0, 1584)),
                        footerDistanceCm = PointsToCm(SafeFormattingNumber(pageSetup.FooterDistance, 0, 1584)),
                        differentFirstPage = TriStateBoolean(SafeFormattingInteger(pageSetup.DifferentFirstPageHeaderFooter)),
                        mirrorMargins = TriStateBoolean(SafeFormattingInteger(pageSetup.MirrorMargins)),
                        columns = ReadColumnLayout(pageSetup),
                    });
                }
                finally
                {
                    ReleaseCom(pageSetupObject);
                    ReleaseCom(sectionRangeObject);
                    ReleaseCom(sectionObject);
                }
            }

            return new
            {
                document = (string)document.Name,
                sectionCount,
                startSection = selected.Start,
                endSection = selected.End,
                sections = results,
                saved = (bool)document.Saved,
            };
        }
        finally
        {
            ReleaseCom(sectionsObject);
        }
    }

    private static object SetColumns(dynamic document, JsonElement args)
    {
        var columnCount = GetRequiredInteger(args, "columnCount", 1, MaxTextColumns);
        var spacingCm = GetOptionalNullableDouble(args, "spacingCm", 0, 10) ?? (columnCount == 1 ? 0 : 1.25);
        var equalWidthArgument = GetOptionalNullableBoolean(args, "equalWidth");
        var lineBetween = GetOptionalBoolean(args, "lineBetween", false);
        var widthsCm = GetOptionalDoubleArray(args, "widthsCm", 0.1, 50);
        var customWidths = widthsCm is not null;
        var equalWidth = customWidths ? false : equalWidthArgument ?? true;

        if (columnCount == 1 && lineBetween)
        {
            throw new ArgumentException("lineBetween nie może być włączone przy jednej kolumnie.");
        }
        if (customWidths && equalWidthArgument == true)
        {
            throw new ArgumentException("widthsCm wymaga equalWidth: false albo pominięcia equalWidth.");
        }
        if (!equalWidth && !customWidths)
        {
            throw new ArgumentException("Przy equalWidth: false podaj widthsCm dla każdej kolumny.");
        }
        if (widthsCm is not null && widthsCm.Count != columnCount)
        {
            throw new ArgumentException($"widthsCm musi zawierać dokładnie {columnCount} wartości.");
        }

        object? sectionsObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        try
        {
            sectionsObject = document.Sections;
            dynamic sections = sectionsObject;
            var sectionCount = (int)sections.Count;
            var startSection = GetOptionalNullableInteger(args, "startSection", 1, 10_000);
            var endSection = GetOptionalNullableInteger(args, "endSection", 1, 10_000);
            var selected = ResolveSectionSelection(sectionCount, startSection, endSection);
            var layoutsBefore = ReadAllSectionColumnLayouts(sectionsObject);

            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: układ kolumn");
            undoRecordStarted = true;

            var verified = new List<object>();
            for (var index = selected.Start; index <= selected.End; index++)
            {
                object? sectionObject = null;
                object? sectionRangeObject = null;
                object? pageSetupObject = null;
                object? textColumnsObject = null;
                try
                {
                    sectionObject = sections.Item(index);
                    sectionRangeObject = ((dynamic)sectionObject).Range;
                    // A Range-scoped PageSetup is more reliable than the Section
                    // proxy in Word LTSC when continuous section breaks are mixed
                    // with later layout changes.
                    pageSetupObject = ((dynamic)sectionRangeObject).PageSetup;
                    dynamic pageSetup = pageSetupObject;
                    ValidateColumnWidthsFit(pageSetup, columnCount, spacingCm, widthsCm);

                    textColumnsObject = pageSetup.TextColumns;
                    dynamic textColumns = textColumnsObject;
                    changesApplied = true;
                    textColumns.SetCount(columnCount);
                    textColumns.LineBetween = lineBetween ? -1 : 0;

                    if (widthsCm is null)
                    {
                        textColumns.EvenlySpaced = -1;
                        if (columnCount > 1) textColumns.Spacing = CmToPoints(spacingCm);
                    }
                    else
                    {
                        textColumns.EvenlySpaced = 0;
                        for (var columnIndex = 1; columnIndex <= columnCount; columnIndex++)
                        {
                            object? columnObject = null;
                            try
                            {
                                columnObject = textColumns.Item(columnIndex);
                                dynamic column = columnObject;
                                column.Width = CmToPoints(widthsCm[columnIndex - 1]);
                                if (columnIndex < columnCount) column.SpaceAfter = CmToPoints(spacingCm);
                            }
                            finally
                            {
                                ReleaseCom(columnObject);
                            }
                        }
                    }

                    var actual = ReadColumnLayout(pageSetup);
                    VerifyColumnLayout(index, actual, columnCount, equalWidth, lineBetween, spacingCm, widthsCm);
                    verified.Add(new { section = index, columns = actual });
                }
                finally
                {
                    ReleaseCom(textColumnsObject);
                    ReleaseCom(pageSetupObject);
                    ReleaseCom(sectionRangeObject);
                    ReleaseCom(sectionObject);
                }
            }

            var layoutsAfter = ReadAllSectionColumnLayouts(sectionsObject);
            VerifyUnselectedColumnLayoutsUnchanged(layoutsBefore, layoutsAfter, selected.Start, selected.End);

            WordPerformance.Repaginate(document);
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;
            var shouldSave = GetOptionalBoolean(args, "save", true);
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "set_columns",
                saved = (bool)document.Saved,
                details = new
                {
                    sectionCount,
                    startSection = selected.Start,
                    endSection = selected.End,
                    changedSections = selected.End - selected.Start + 1,
                    columnCount,
                    equalWidth,
                    lineBetween,
                    spacingCm,
                    widthsCm,
                    verified = true,
                    unselectedSectionsPreserved = true,
                    atomicUndoRecord = true,
                    sections = verified,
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
                $"Nie udało się bezpiecznie ustawić kolumn. Zmiany zostały wycofane. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            ReleaseCom(sectionsObject);
        }
    }

    private static ColumnLayout ReadColumnLayout(dynamic pageSetup)
    {
        object? textColumnsObject = null;
        var widths = new List<double?>();
        var spaces = new List<double?>();
        try
        {
            textColumnsObject = pageSetup.TextColumns;
            dynamic textColumns = textColumnsObject;
            var count = (int)textColumns.Count;
            for (var index = 1; index <= count; index++)
            {
                object? columnObject = null;
                try
                {
                    columnObject = textColumns.Item(index);
                    dynamic column = columnObject;
                    widths.Add(PointsToCm(SafeFormattingNumber(column.Width, 0, 3168)));
                    spaces.Add(index < count
                        ? PointsToCm(SafeFormattingNumber(column.SpaceAfter, 0, 3168))
                        : null);
                }
                finally
                {
                    ReleaseCom(columnObject);
                }
            }

            return new ColumnLayout(
                count,
                TriStateBoolean(SafeFormattingInteger(textColumns.EvenlySpaced)),
                TriStateBoolean(SafeFormattingInteger(textColumns.LineBetween)),
                count > 1 ? PointsToCm(SafeFormattingNumber(textColumns.Spacing, 0, 3168)) : null,
                widths,
                spaces);
        }
        finally
        {
            ReleaseCom(textColumnsObject);
        }
    }

    private static IReadOnlyList<ColumnLayout> ReadAllSectionColumnLayouts(object sectionsObject)
    {
        dynamic sections = sectionsObject;
        var result = new List<ColumnLayout>();
        for (var index = 1; index <= (int)sections.Count; index++)
        {
            object? sectionObject = null;
            object? pageSetupObject = null;
            try
            {
                sectionObject = sections.Item(index);
                pageSetupObject = ((dynamic)sectionObject).PageSetup;
                result.Add(ReadColumnLayout((dynamic)pageSetupObject));
            }
            finally
            {
                ReleaseCom(pageSetupObject);
                ReleaseCom(sectionObject);
            }
        }
        return result;
    }

    private static void VerifyUnselectedColumnLayoutsUnchanged(
        IReadOnlyList<ColumnLayout> before,
        IReadOnlyList<ColumnLayout> after,
        int selectedStart,
        int selectedEnd)
    {
        if (before.Count != after.Count)
        {
            throw new InvalidOperationException("Liczba sekcji zmieniła się podczas ustawiania kolumn.");
        }
        for (var index = 0; index < before.Count; index++)
        {
            var section = index + 1;
            if (section >= selectedStart && section <= selectedEnd) continue;
            if (!ColumnLayoutsEquivalent(before[index], after[index]))
            {
                throw new InvalidOperationException(
                    $"Word zmienił kolumny w nieobjętej operacją sekcji {section}.");
            }
        }
    }

    private static bool ColumnLayoutsEquivalent(ColumnLayout left, ColumnLayout right)
    {
        if (left.Count != right.Count || left.EqualWidth != right.EqualWidth ||
            left.LineBetween != right.LineBetween ||
            !NullableClose(left.SpacingCm, right.SpacingCm)) return false;
        if (left.WidthsCm.Count != right.WidthsCm.Count ||
            left.SpaceAfterCm.Count != right.SpaceAfterCm.Count) return false;
        for (var index = 0; index < left.WidthsCm.Count; index++)
        {
            if (!NullableClose(left.WidthsCm[index], right.WidthsCm[index]) ||
                !NullableClose(left.SpaceAfterCm[index], right.SpaceAfterCm[index])) return false;
        }
        return true;
    }

    private static bool NullableClose(double? left, double? right)
    {
        if (!left.HasValue || !right.HasValue) return left.HasValue == right.HasValue;
        return Math.Abs(left.Value - right.Value) <= 0.02;
    }

    private static void VerifyColumnLayout(
        int section,
        ColumnLayout actual,
        int expectedCount,
        bool expectedEqualWidth,
        bool expectedLineBetween,
        double expectedSpacingCm,
        IReadOnlyList<double>? expectedWidthsCm)
    {
        if (actual.Count != expectedCount ||
            actual.EqualWidth != expectedEqualWidth ||
            actual.LineBetween != expectedLineBetween)
        {
            throw new InvalidOperationException($"Weryfikacja kolumn sekcji {section} nie powiodła się.");
        }

        if (expectedCount > 1 && expectedEqualWidth &&
            (!actual.SpacingCm.HasValue || Math.Abs(actual.SpacingCm.Value - expectedSpacingCm) > 0.08))
        {
            throw new InvalidOperationException($"Word ustawił inny odstęp kolumn w sekcji {section}.");
        }

        if (expectedWidthsCm is not null)
        {
            for (var index = 0; index < expectedWidthsCm.Count; index++)
            {
                if (!actual.WidthsCm[index].HasValue ||
                    Math.Abs(actual.WidthsCm[index]!.Value - expectedWidthsCm[index]) > 0.08)
                {
                    throw new InvalidOperationException($"Word ustawił inną szerokość kolumny {index + 1} w sekcji {section}.");
                }
                if (index < expectedWidthsCm.Count - 1 &&
                    (!actual.SpaceAfterCm[index].HasValue ||
                     Math.Abs(actual.SpaceAfterCm[index]!.Value - expectedSpacingCm) > 0.08))
                {
                    throw new InvalidOperationException($"Word ustawił inny odstęp za kolumną {index + 1} w sekcji {section}.");
                }
            }
        }
    }

    private static void ValidateColumnWidthsFit(
        dynamic pageSetup,
        int columnCount,
        double spacingCm,
        IReadOnlyList<double>? widthsCm)
    {
        if (widthsCm is null) return;
        var pageWidth = SafeFormattingNumber(pageSetup.PageWidth, 0, 3168);
        var left = SafeFormattingNumber(pageSetup.LeftMargin, 0, 1584);
        var right = SafeFormattingNumber(pageSetup.RightMargin, 0, 1584);
        var gutter = SafeFormattingNumber(pageSetup.Gutter, 0, 1584) ?? 0;
        if (!pageWidth.HasValue || !left.HasValue || !right.HasValue) return;

        var availableCm = PointsToCm(pageWidth.Value - left.Value - right.Value - gutter) ?? 0;
        var requiredCm = widthsCm.Sum() + spacingCm * Math.Max(0, columnCount - 1);
        if (requiredCm > availableCm + 0.05)
        {
            throw new ArgumentException(
                $"Kolumny wymagają {requiredCm:0.##} cm, a dostępna szerokość tekstu wynosi {availableCm:0.##} cm.");
        }
    }

    private static IReadOnlyList<double>? GetOptionalDoubleArray(
        JsonElement args,
        string name,
        double minimum,
        double maximum)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return null;
        if (value.ValueKind != JsonValueKind.Array)
        {
            throw new ArgumentException($"{name} musi być tablicą liczb.");
        }

        var result = new List<double>();
        foreach (var item in value.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Number || !item.TryGetDouble(out var number) ||
                number < minimum || number > maximum)
            {
                throw new ArgumentOutOfRangeException(name, $"Każda wartość {name} musi należeć do zakresu {minimum}–{maximum}.");
            }
            result.Add(number);
        }
        return result;
    }

    private static int? TryGetPhysicalPage(dynamic document, int start, int end)
    {
        object? rangeObject = null;
        try
        {
            rangeObject = document.Range(start, Math.Max(start, end));
            dynamic range = rangeObject;
            return Convert.ToInt32(range.Information[WdActiveEndPageNumber]);
        }
        catch
        {
            return null;
        }
        finally
        {
            ReleaseCom(rangeObject);
        }
    }
}
