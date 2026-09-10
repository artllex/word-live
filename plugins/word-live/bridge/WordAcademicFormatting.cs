using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private static bool RunAcademicFormattingGuardSelfTest()
    {
        var protectedRanges = new[]
        {
            new AcademicProtectedRange(20, 40),
            new AcademicProtectedRange(60, 70),
        };
        var segments = BuildAcademicFormattingSegments(0, 100, protectedRanges);
        var before = new[]
        {
            new AcademicEquationGuard(1, 1, 25, 30, "E=mc²", 1, "Cambria Math|12", 20, 40, "numbered-table-1x3", 1, 3, true, "1", "E=mc²\a(1)", "cells"),
        };
        var same = before.ToArray();
        var changed = new[]
        {
            before[0] with { SequenceNumber = "2" },
        };
        var codeBefore = new[]
        {
            new AcademicCodeGuard("WordLiveCode_test", 10, 20, "print('ok')", "abc"),
        };
        var codeChanged = new[]
        {
            codeBefore[0] with { FormattingFingerprint = "def" },
        };

        return segments.SequenceEqual(new[]
               {
                   new AcademicProtectedRange(0, 20),
                   new AcademicProtectedRange(40, 60),
                   new AcademicProtectedRange(70, 100),
               }) &&
               AcademicEquationGuardsEqual(before, same, out _) &&
               !AcademicEquationGuardsEqual(before, changed, out var mismatch) &&
               mismatch.Contains("numer", StringComparison.OrdinalIgnoreCase) &&
               AcademicCodeGuardsEqual(codeBefore, codeBefore.ToArray(), out _) &&
               !AcademicCodeGuardsEqual(codeBefore, codeChanged, out _);
    }

    private static object ApplyAcademicFormatSafely(dynamic document, JsonElement args)
    {
        var bodyFontName = GetOptionalNullableString(args, "bodyFontName") ?? "Times New Roman";
        var bodyFontSize = GetOptionalNullableDouble(args, "bodyFontSize", 8, 24) ?? 12;
        var chapterHeadingSize = GetOptionalNullableDouble(args, "chapterHeadingSize", 8, 36) ?? 14;
        var sectionHeadingSize = GetOptionalNullableDouble(args, "sectionHeadingSize", 8, 36) ?? 12;
        var firstLineIndentCm = GetOptionalNullableDouble(args, "firstLineIndentCm", 0, 5) ?? 1.25;
        var lineSpacing = GetOptionalString(args, "lineSpacing", "1.5");
        var topMarginCm = GetOptionalNullableDouble(args, "topMarginCm", 0, 10) ?? 2.5;
        var bottomMarginCm = GetOptionalNullableDouble(args, "bottomMarginCm", 0, 10) ?? 2.5;
        var leftMarginCm = GetOptionalNullableDouble(args, "leftMarginCm", 0, 10) ?? 3.5;
        var rightMarginCm = GetOptionalNullableDouble(args, "rightMarginCm", 0, 10) ?? 2.5;
        var headingDetection = GetOptionalBoolean(args, "headingDetection", true);
        var chapterPageBreak = GetOptionalBoolean(args, "chapterPageBreak", true);
        var chapterAlignment = GetOptionalString(args, "chapterAlignment", "left");
        var clearDirectFormatting = GetOptionalBoolean(args, "clearDirectFormatting", true);
        var preserveFirstSectionFormatting = GetOptionalBoolean(args, "preserveFirstSectionFormatting", false);
        var formatFootnotes = GetOptionalBoolean(args, "formatFootnotes", true);
        var footnoteFontName = GetOptionalNullableString(args, "footnoteFontName") ?? bodyFontName;
        var footnoteFontSize = GetOptionalNullableDouble(args, "footnoteFontSize", 6, 18) ?? 10;
        var footnoteLineSpacing = GetOptionalString(args, "footnoteLineSpacing", "single");
        var shouldSave = GetOptionalBoolean(args, "save", true);

        ValidateAcademicLineSpacing(lineSpacing, "lineSpacing");
        ValidateAcademicLineSpacing(footnoteLineSpacing, "footnoteLineSpacing");

        WordPerformance.Repaginate(document);
        var equationGuardsBefore = ReadAcademicEquationGuards((object)document);
        var codeGuardsBefore = ReadAcademicCodeGuards((object)document);
        var automaticListRanges = ReadAcademicAutomaticListProtectedRanges((object)document);
        var firstSectionRange = preserveFirstSectionFormatting
            ? ReadAcademicFirstSectionProtectedRange((object)document)
            : null;
        var protectedRanges = equationGuardsBefore
            .Where(item => item.StoryType == 1)
            .Select(item => new AcademicProtectedRange(item.ProtectionStart, item.ProtectionEnd))
            .Concat(ReadAcademicVisualProtectedRanges((object)document))
            .Concat(codeGuardsBefore.Select(item => new AcademicProtectedRange(item.ProtectionStart, item.ProtectionEnd)))
            .Concat(automaticListRanges)
            .Concat(firstSectionRange.HasValue
                ? new[] { firstSectionRange.Value }
                : Array.Empty<AcademicProtectedRange>())
            .ToArray();

        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;
        IReadOnlyList<AcademicEquationGuard>? equationGuardsExpected = null;
        var equationNumbersFormatted = 0;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: format akademicki");
            undoRecordStarted = true;

            changesApplied = true;
            equationNumbersFormatted = FormatAcademicEquationNumbers(
                (object)document,
                bodyFontName,
                bodyFontSize);
            equationGuardsExpected = ReadAcademicEquationGuards((object)document);
            var formattedSegments = FormatAcademicBodyOutsideEquations(
                (object)document,
                protectedRanges,
                bodyFontName,
                bodyFontSize,
                lineSpacing,
                firstLineIndentCm,
                clearDirectFormatting);
            var headingCount = headingDetection
                ? FormatAcademicHeadingsOutsideEquations(
                    (object)document,
                    protectedRanges,
                    bodyFontName,
                    chapterHeadingSize,
                    sectionHeadingSize,
                    chapterPageBreak,
                    chapterAlignment)
                : 0;
            var footnotesFormatted = formatFootnotes
                ? FormatAcademicFootnotes(
                    (object)document,
                    footnoteFontName,
                    footnoteFontSize,
                    footnoteLineSpacing)
                : 0;

            int sections;
            var pageChanges = ApplyPageLayoutCore(
                (object)document,
                "a4",
                "portrait",
                null,
                null,
                topMarginCm,
                bottomMarginCm,
                leftMarginCm,
                rightMarginCm,
                0,
                1.25,
                1.25,
                false,
                false,
                null,
                null,
                out sections);

            WordPerformance.Repaginate(document);
            var equationGuardsAfter = ReadAcademicEquationGuards((object)document);
            if (!AcademicEquationGuardsEqual(equationGuardsExpected!, equationGuardsAfter, out var mismatch))
            {
                throw new InvalidOperationException(
                    $"Kontrola bloków równań nie powiodła się: {mismatch}");
            }
            var codeGuardsAfter = ReadAcademicCodeGuards((object)document);
            if (!AcademicCodeGuardsEqual(codeGuardsBefore, codeGuardsAfter, out var codeMismatch))
            {
                throw new InvalidOperationException(
                    $"Kontrola bloków kodu nie powiodła się: {codeMismatch}");
            }

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "apply_academic_format",
                saved = (bool)document.Saved,
                details = new
                {
                    profile = "polish-thesis",
                    bodyFontName,
                    bodyFontSize,
                    lineSpacing,
                    firstLineIndentCm,
                    marginsCm = new { top = topMarginCm, bottom = bottomMarginCm, left = leftMarginCm, right = rightMarginCm },
                    headingDetection,
                    headingsFormatted = headingCount,
                    chapterPageBreak,
                    chapterAlignment,
                    clearDirectFormatting,
                    preserveFirstSectionFormatting,
                    formatFootnotes,
                    footnoteFontName,
                    footnoteFontSize,
                    footnoteLineSpacing,
                    footnotesFormatted,
                    equationsProtected = equationGuardsBefore.Count,
                    numberedEquationBlocksProtected = equationGuardsBefore.Count(item => item.Container == "numbered-table-1x3"),
                    equationTablesProtected = equationGuardsBefore.Count(item => item.Container.EndsWith("table-1x3", StringComparison.Ordinal)),
                    equationFormattingVerified = true,
                    equationNumberFontName = bodyFontName,
                    equationNumberFontSize = bodyFontSize,
                    equationNumbersFormatted,
                    codeBlocksProtected = codeGuardsBefore.Count,
                    codeFormattingVerified = true,
                    automaticListsProtected = automaticListRanges.Count,
                    firstSectionProtected = firstSectionRange.HasValue,
                    formattedBodySegments = formattedSegments,
                    sections,
                    pageChanges,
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
                    WordPerformance.Repaginate(document);
                    var restored = ReadAcademicEquationGuards((object)document);
                    var restoredCode = ReadAcademicCodeGuards((object)document);
                    rollbackVerified = AcademicEquationGuardsEqual(equationGuardsBefore, restored, out _) &&
                                       AcademicCodeGuardsEqual(codeGuardsBefore, restoredCode, out _);
                }
                catch
                {
                    rollbackVerified = false;
                }
            }

            if (!rollbackVerified)
            {
                throw new InvalidOperationException(
                    $"Nie udało się bezpiecznie zastosować profilu akademickiego ani potwierdzić automatycznego wycofania. " +
                    $"Dokumentu nie zapisano. {error.Message}",
                    error);
            }

            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie zastosować profilu akademickiego. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static int FormatAcademicEquationNumbers(
        object documentObject,
        string fontName,
        double fontSize)
    {
        dynamic document = documentObject;
        object? tablesObject = null;
        var formatted = 0;
        try
        {
            tablesObject = document.Tables;
            dynamic tables = tablesObject;
            for (var tableIndex = 1; tableIndex <= (int)tables.Count; tableIndex++)
            {
                object? tableObject = null;
                object? rowsObject = null;
                object? columnsObject = null;
                object? cellObject = null;
                object? rangeObject = null;
                try
                {
                    tableObject = tables.Item(tableIndex);
                    rowsObject = ((dynamic)tableObject).Rows;
                    columnsObject = ((dynamic)tableObject).Columns;
                    if ((int)((dynamic)rowsObject).Count != 1 ||
                        (int)((dynamic)columnsObject).Count != 3)
                    {
                        continue;
                    }

                    cellObject = ((dynamic)tableObject).Cell(1, 3);
                    rangeObject = ((dynamic)cellObject).Range;
                    if (!HasEquationSequenceField(rangeObject)) continue;
                    ApplyEquationNumberFont(rangeObject, fontName, fontSize);
                    formatted++;
                }
                catch (COMException)
                {
                    // Irregular tables are not equation-numbering blocks.
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(cellObject);
                    ReleaseCom(columnsObject);
                    ReleaseCom(rowsObject);
                    ReleaseCom(tableObject);
                }
            }
            return formatted;
        }
        finally
        {
            ReleaseCom(tablesObject);
        }
    }

    private static int FormatAcademicBodyOutsideEquations(
        object documentObject,
        IReadOnlyList<AcademicProtectedRange> protectedRanges,
        string fontName,
        double fontSize,
        string lineSpacing,
        double firstLineIndentCm,
        bool clearDirectFormatting)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        try
        {
            contentObject = document.Content;
            var contentStart = (int)((dynamic)contentObject).Start;
            var contentEnd = (int)((dynamic)contentObject).End;
            var segments = BuildAcademicFormattingSegments(contentStart, contentEnd, protectedRanges);
            foreach (var segment in segments)
            {
                object? rangeObject = null;
                object? fontObject = null;
                object? shadingObject = null;
                object? paragraphFormatObject = null;
                try
                {
                    rangeObject = document.Range(segment.Start, segment.End);
                    dynamic range = rangeObject;
                    if (clearDirectFormatting)
                    {
                        ResetRangeFormattingCore(range, resetToNormal: true);
                    }

                    fontObject = range.Font;
                    dynamic font = fontObject;
                    ApplyFontFamily(fontObject, fontName);
                    font.Size = (float)fontSize;
                    font.Color = PythonSyntax.Rgb(0, 0, 0);
                    font.Bold = 0;
                    font.Italic = 0;
                    font.Underline = 0;

                    shadingObject = range.Shading;
                    ((dynamic)shadingObject).BackgroundPatternColor = WdColorAutomatic;

                    paragraphFormatObject = range.ParagraphFormat;
                    dynamic paragraphFormat = paragraphFormatObject;
                    paragraphFormat.Alignment = 3;
                    ApplyLineSpacing(paragraphFormat, lineSpacing);
                    paragraphFormat.FirstLineIndent = CmToPoints(firstLineIndentCm);
                    paragraphFormat.LeftIndent = 0f;
                    paragraphFormat.RightIndent = 0f;
                    paragraphFormat.SpaceBefore = 0f;
                    paragraphFormat.SpaceAfter = 0f;
                    paragraphFormat.KeepWithNext = 0;
                    paragraphFormat.KeepTogether = 0;
                    paragraphFormat.PageBreakBefore = 0;
                    paragraphFormat.WidowControl = -1;
                }
                finally
                {
                    ReleaseCom(paragraphFormatObject);
                    ReleaseCom(shadingObject);
                    ReleaseCom(fontObject);
                    ReleaseCom(rangeObject);
                }
            }
            return segments.Count;
        }
        finally
        {
            ReleaseCom(contentObject);
        }
    }

    private static int FormatAcademicHeadingsOutsideEquations(
        object documentObject,
        IReadOnlyList<AcademicProtectedRange> protectedRanges,
        string bodyFontName,
        double chapterHeadingSize,
        double sectionHeadingSize,
        bool chapterPageBreak,
        string chapterAlignment)
    {
        dynamic document = documentObject;
        object? paragraphsObject = null;
        var headingCount = 0;
        try
        {
            paragraphsObject = document.Paragraphs;
            dynamic paragraphs = paragraphsObject;
            var paragraphCount = (int)paragraphs.Count;
            for (var index = 1; index <= paragraphCount; index++)
            {
                object? paragraphObject = null;
                object? paragraphRangeObject = null;
                object? headingFontObject = null;
                object? headingFormatObject = null;
                try
                {
                    paragraphObject = paragraphs.Item(index);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    dynamic paragraphRange = paragraphRangeObject;
                    var paragraphStart = (int)paragraphRange.Start;
                    var paragraphEnd = (int)paragraphRange.End;
                    if (protectedRanges.Any(item => RangesOverlap(paragraphStart, paragraphEnd, item.Start, item.End)))
                    {
                        continue;
                    }

                    var text = StripFinalParagraph(Convert.ToString(paragraphRange.Text) ?? string.Empty).Trim();
                    var level = DetectAcademicHeadingLevel(text);
                    if (level == 0)
                    {
                        if (text.Length == 0)
                        {
                            headingFormatObject = paragraphRange.ParagraphFormat;
                            ((dynamic)headingFormatObject).FirstLineIndent = 0f;
                        }
                        continue;
                    }

                    headingCount++;
                    level = Math.Min(level, 9);
                    paragraphRange.Style = -(level + 1);
                    headingFontObject = paragraphRange.Font;
                    dynamic headingFont = headingFontObject;
                    ApplyFontFamily(headingFontObject, bodyFontName);
                    headingFont.Size = (float)(level == 1 ? chapterHeadingSize : sectionHeadingSize);
                    headingFont.Color = PythonSyntax.Rgb(0, 0, 0);
                    headingFont.Bold = -1;
                    headingFont.Italic = 0;
                    headingFont.Underline = 0;

                    headingFormatObject = paragraphRange.ParagraphFormat;
                    dynamic headingFormat = headingFormatObject;
                    headingFormat.Alignment = level == 1 ? AlignmentId(chapterAlignment) : 0;
                    headingFormat.FirstLineIndent = 0f;
                    headingFormat.LeftIndent = 0f;
                    headingFormat.RightIndent = 0f;
                    headingFormat.SpaceBefore = level == 1 ? 18f : 12f;
                    headingFormat.SpaceAfter = level == 1 ? 12f : 6f;
                    headingFormat.KeepWithNext = -1;
                    headingFormat.KeepTogether = -1;
                    headingFormat.PageBreakBefore = level == 1 && chapterPageBreak ? -1 : 0;
                }
                finally
                {
                    ReleaseCom(headingFormatObject);
                    ReleaseCom(headingFontObject);
                    ReleaseCom(paragraphRangeObject);
                    ReleaseCom(paragraphObject);
                }
            }
            return headingCount;
        }
        finally
        {
            ReleaseCom(paragraphsObject);
        }
    }

    private static int FormatAcademicFootnotes(
        object documentObject,
        string fontName,
        double fontSize,
        string lineSpacing)
    {
        dynamic document = documentObject;
        object? footnotesObject = null;
        try
        {
            footnotesObject = document.Footnotes;
            dynamic footnotes = footnotesObject;
            var count = (int)footnotes.Count;
            for (var index = 1; index <= count; index++)
            {
                object? footnoteObject = null;
                object? rangeObject = null;
                object? paragraphFormatObject = null;
                try
                {
                    footnoteObject = footnotes.Item(index);
                    rangeObject = ((dynamic)footnoteObject).Range;
                    dynamic range = rangeObject;
                    FormatAcademicNoteFontOutsideEquations(rangeObject, fontName, fontSize);

                    paragraphFormatObject = range.ParagraphFormat;
                    dynamic paragraphFormat = paragraphFormatObject;
                    paragraphFormat.Alignment = 3;
                    ApplyLineSpacing(paragraphFormat, lineSpacing);
                    paragraphFormat.FirstLineIndent = 0f;
                    paragraphFormat.LeftIndent = 0f;
                    paragraphFormat.RightIndent = 0f;
                    paragraphFormat.SpaceBefore = 0f;
                    paragraphFormat.SpaceAfter = 0f;
                    paragraphFormat.WidowControl = -1;
                }
                finally
                {
                    ReleaseCom(paragraphFormatObject);
                    ReleaseCom(rangeObject);
                    ReleaseCom(footnoteObject);
                }
            }
            return count;
        }
        finally
        {
            ReleaseCom(footnotesObject);
        }
    }

    private static void FormatAcademicNoteFontOutsideEquations(
        object noteRangeObject,
        string fontName,
        double fontSize)
    {
        dynamic noteRange = noteRangeObject;
        object? equationsObject = null;
        var protectedRanges = new List<AcademicProtectedRange>();
        try
        {
            equationsObject = noteRange.OMaths;
            dynamic equations = equationsObject;
            for (var index = 1; index <= (int)equations.Count; index++)
            {
                object? equationObject = null;
                object? equationRangeObject = null;
                try
                {
                    equationObject = equations.Item(index);
                    equationRangeObject = ((dynamic)equationObject).Range;
                    protectedRanges.Add(new AcademicProtectedRange(
                        (int)((dynamic)equationRangeObject).Start,
                        (int)((dynamic)equationRangeObject).End));
                }
                finally
                {
                    ReleaseCom(equationRangeObject);
                    ReleaseCom(equationObject);
                }
            }

            var segments = BuildAcademicFormattingSegments(
                (int)noteRange.Start,
                (int)noteRange.End,
                protectedRanges);
            foreach (var segment in segments)
            {
                object? segmentObject = null;
                object? fontObject = null;
                try
                {
                    segmentObject = noteRange.Duplicate;
                    ((dynamic)segmentObject).SetRange(segment.Start, segment.End);
                    fontObject = ((dynamic)segmentObject).Font;
                    dynamic font = fontObject;
                    ApplyFontFamily(fontObject, fontName);
                    font.Size = (float)fontSize;
                    font.Color = PythonSyntax.Rgb(0, 0, 0);
                }
                finally
                {
                    ReleaseCom(fontObject);
                    ReleaseCom(segmentObject);
                }
            }
        }
        finally
        {
            ReleaseCom(equationsObject);
        }
    }

    private static IReadOnlyList<AcademicEquationGuard> ReadAcademicEquationGuards(object documentObject)
    {
        dynamic document = documentObject;
        object? equationsObject = null;
        var guards = new List<AcademicEquationGuard>();
        try
        {
            equationsObject = document.OMaths;
            dynamic equations = equationsObject;
            var count = (int)equations.Count;
            for (var index = 1; index <= count; index++)
            {
                object? equationObject = null;
                object? equationRangeObject = null;
                object? functionsObject = null;
                try
                {
                    equationObject = equations.Item(index);
                    dynamic equation = equationObject;
                    equationRangeObject = equation.Range;
                    dynamic equationRange = equationRangeObject;
                    var start = (int)equationRange.Start;
                    var end = (int)equationRange.End;
                    var storyType = (int)equationRange.StoryType;
                    var text = CleanEquationText(Convert.ToString(equationRange.Text) ?? string.Empty);
                    var equationFontFingerprint = ReadAcademicRangeFontFingerprint(equationRangeObject);
                    var functionCount = 0;
                    try
                    {
                        functionsObject = equation.Functions;
                        functionCount = (int)((dynamic)functionsObject).Count;
                    }
                    catch (COMException)
                    {
                        functionCount = -1;
                    }

                    var table = storyType == 1 ? FindContainingEquationTable(documentObject, start, end) : null;
                    var protectTable = table is not null &&
                                       (table.AutomaticNumbering || (table.Rows == 1 && table.Columns == 3));
                    var container = table is null
                        ? "inline-or-standalone"
                        : table.AutomaticNumbering && table.Rows == 1 && table.Columns == 3
                            ? "numbered-table-1x3"
                            : table.Rows == 1 && table.Columns == 3
                                ? "equation-table-1x3"
                                : "table";
                    guards.Add(new AcademicEquationGuard(
                        index,
                        storyType,
                        start,
                        end,
                        text,
                        functionCount,
                        equationFontFingerprint,
                        protectTable ? table!.Start : start,
                        protectTable ? table!.End : end,
                        container,
                        table?.Rows,
                        table?.Columns,
                        table?.AutomaticNumbering ?? false,
                        table?.EquationNumber,
                        protectTable ? ReadAcademicTableText(documentObject, table!.TableNumber) : null,
                        protectTable
                            ? ReadAcademicTableFormattingFingerprint(
                                documentObject,
                                table!.TableNumber,
                                table.Rows,
                                table.Columns)
                            : null));
                }
                finally
                {
                    ReleaseCom(functionsObject);
                    ReleaseCom(equationRangeObject);
                    ReleaseCom(equationObject);
                }
            }
            return guards;
        }
        finally
        {
            ReleaseCom(equationsObject);
        }
    }

    private static string ReadAcademicTableText(object documentObject, int tableNumber)
    {
        object? tablesObject = null;
        object? tableObject = null;
        object? rangeObject = null;
        try
        {
            tablesObject = ((dynamic)documentObject).Tables;
            tableObject = ((dynamic)tablesObject).Item(tableNumber);
            rangeObject = ((dynamic)tableObject).Range;
            return Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty;
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(tableObject);
            ReleaseCom(tablesObject);
        }
    }

    private static string ReadAcademicRangeFontFingerprint(object rangeObject)
    {
        object? fontObject = null;
        try
        {
            fontObject = ((dynamic)rangeObject).Font;
            dynamic font = fontObject;
            return string.Join("|",
                AcademicFormatValue(font.Name),
                AcademicFormatValue(font.NameAscii),
                AcademicFormatValue(font.NameOther),
                AcademicFormatValue(font.Size),
                AcademicFormatValue(font.Bold),
                AcademicFormatValue(font.Italic),
                AcademicFormatValue(font.Superscript),
                AcademicFormatValue(font.Subscript));
        }
        finally
        {
            ReleaseCom(fontObject);
        }
    }

    private static string ReadAcademicTableFormattingFingerprint(
        object documentObject,
        int tableNumber,
        int? rows,
        int? columns)
    {
        object? tablesObject = null;
        object? tableObject = null;
        var values = new List<string>();
        try
        {
            tablesObject = ((dynamic)documentObject).Tables;
            tableObject = ((dynamic)tablesObject).Item(tableNumber);
            dynamic table = tableObject;
            if (!rows.HasValue || !columns.HasValue || rows.Value * columns.Value > 100)
            {
                return "unavailable-grid";
            }

            for (var row = 1; row <= rows.Value; row++)
            {
                for (var column = 1; column <= columns.Value; column++)
                {
                    object? cellObject = null;
                    object? rangeObject = null;
                    object? paragraphFormatObject = null;
                    object? fontObject = null;
                    try
                    {
                        cellObject = table.Cell(row, column);
                        rangeObject = ((dynamic)cellObject).Range;
                        paragraphFormatObject = ((dynamic)rangeObject).ParagraphFormat;
                        fontObject = ((dynamic)rangeObject).Font;
                        dynamic paragraph = paragraphFormatObject;
                        dynamic font = fontObject;
                        values.Add(string.Join("|",
                            row,
                            column,
                            AcademicFormatValue(paragraph.Alignment),
                            AcademicFormatValue(paragraph.FirstLineIndent),
                            AcademicFormatValue(paragraph.LeftIndent),
                            AcademicFormatValue(paragraph.RightIndent),
                            AcademicFormatValue(paragraph.SpaceBefore),
                            AcademicFormatValue(paragraph.SpaceAfter),
                            AcademicFormatValue(paragraph.LineSpacingRule),
                            AcademicFormatValue(paragraph.LineSpacing),
                            AcademicFormatValue(font.Name),
                            AcademicFormatValue(font.Size)));
                    }
                    finally
                    {
                        ReleaseCom(fontObject);
                        ReleaseCom(paragraphFormatObject);
                        ReleaseCom(rangeObject);
                        ReleaseCom(cellObject);
                    }
                }
            }
            return string.Join(";", values);
        }
        catch (COMException)
        {
            return "unavailable-grid";
        }
        finally
        {
            ReleaseCom(tableObject);
            ReleaseCom(tablesObject);
        }
    }

    private static string AcademicFormatValue(object? value)
    {
        return Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
    }

    private static bool AcademicEquationGuardsEqual(
        IReadOnlyList<AcademicEquationGuard> expected,
        IReadOnlyList<AcademicEquationGuard> actual,
        out string mismatch)
    {
        if (expected.Count != actual.Count)
        {
            mismatch = $"liczba równań zmieniła się z {expected.Count} na {actual.Count}";
            return false;
        }

        for (var index = 0; index < expected.Count; index++)
        {
            var before = expected[index];
            var after = actual[index];
            if (before.StoryType != after.StoryType || before.Start != after.Start || before.End != after.End ||
                !string.Equals(before.Text, after.Text, StringComparison.Ordinal))
            {
                mismatch = $"zakres lub treść równania {index + 1} uległy zmianie";
                return false;
            }
            if (before.FunctionCount != after.FunctionCount)
            {
                mismatch = $"profesjonalna struktura równania {index + 1} uległa zmianie";
                return false;
            }
            if (!string.Equals(before.EquationFontFingerprint, after.EquationFontFingerprint, StringComparison.Ordinal))
            {
                mismatch = $"format czcionki równania {index + 1} uległ zmianie";
                return false;
            }
            if (before.ProtectionStart != after.ProtectionStart || before.ProtectionEnd != after.ProtectionEnd ||
                before.Rows != after.Rows || before.Columns != after.Columns ||
                before.AutomaticSequence != after.AutomaticSequence ||
                !string.Equals(before.Container, after.Container, StringComparison.Ordinal))
            {
                mismatch = $"kontener równania {index + 1} uległ zmianie";
                return false;
            }
            if (!string.Equals(before.SequenceNumber, after.SequenceNumber, StringComparison.Ordinal) ||
                !string.Equals(before.ContainerText, after.ContainerText, StringComparison.Ordinal) ||
                !string.Equals(before.ContainerFormattingFingerprint, after.ContainerFormattingFingerprint, StringComparison.Ordinal))
            {
                mismatch = $"numer lub nawiasy równania {index + 1} uległy zmianie";
                return false;
            }
        }

        mismatch = string.Empty;
        return true;
    }

    private static IReadOnlyList<AcademicProtectedRange> BuildAcademicFormattingSegments(
        int contentStart,
        int contentEnd,
        IEnumerable<AcademicProtectedRange> protectedRanges)
    {
        var ordered = protectedRanges
            .Select(item => new AcademicProtectedRange(
                Math.Clamp(item.Start, contentStart, contentEnd),
                Math.Clamp(item.End, contentStart, contentEnd)))
            .Where(item => item.End > item.Start)
            .OrderBy(item => item.Start)
            .ThenBy(item => item.End)
            .ToArray();
        var merged = new List<AcademicProtectedRange>();
        foreach (var current in ordered)
        {
            if (merged.Count == 0 || current.Start > merged[^1].End)
            {
                merged.Add(current);
            }
            else
            {
                merged[^1] = new AcademicProtectedRange(merged[^1].Start, Math.Max(merged[^1].End, current.End));
            }
        }

        var segments = new List<AcademicProtectedRange>();
        var cursor = contentStart;
        foreach (var blocked in merged)
        {
            if (cursor < blocked.Start) segments.Add(new AcademicProtectedRange(cursor, blocked.Start));
            cursor = Math.Max(cursor, blocked.End);
        }
        if (cursor < contentEnd) segments.Add(new AcademicProtectedRange(cursor, contentEnd));
        return segments;
    }

    private static bool RangesOverlap(int leftStart, int leftEnd, int rightStart, int rightEnd)
    {
        return leftStart < rightEnd && rightStart < leftEnd;
    }

    private static void ValidateAcademicLineSpacing(string value, string argumentName)
    {
        if (value is not ("single" or "1.5" or "double"))
        {
            throw new ArgumentException($"{argumentName} musi mieć wartość single, 1.5 albo double.");
        }
    }
}

internal readonly record struct AcademicProtectedRange(int Start, int End);

internal sealed record AcademicEquationGuard(
    int Equation,
    int StoryType,
    int Start,
    int End,
    string Text,
    int FunctionCount,
    string EquationFontFingerprint,
    int ProtectionStart,
    int ProtectionEnd,
    string Container,
    int? Rows,
    int? Columns,
    bool AutomaticSequence,
    string? SequenceNumber,
    string? ContainerText,
    string? ContainerFormattingFingerprint);
