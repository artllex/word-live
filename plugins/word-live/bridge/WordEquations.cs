using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdAlignParagraphCenter = 1;
    private const int WdAlignParagraphRight = 2;
    private const int WdAlignRowLeft = 0;
    private const int WdAutoFitFixed = 0;
    private const int WdCellAlignVerticalCenter = 1;
    private const int WdFieldEmpty = -1;
    private const int WdPreferredWidthPoints = 3;
    private const int WdAdjustNone = 0;

    internal static bool RunEquationSelfTest()
    {
        var quadratic = LatexEquationConverter.Convert(@"\frac{-b\pm\sqrt{b^2-4ac}}{2a}");
        var summation = LatexEquationConverter.Convert(@"\sum_{i=1}^{n} i^2");
        var matrix = LatexEquationConverter.Convert(
            @"\begin{bmatrix}a & b \\ c & d\end{bmatrix}");

        var rejectedUnknownCommand = false;
        try { LatexEquationConverter.Convert(@"\unknowncommand{x}"); }
        catch (ArgumentException) { rejectedUnknownCommand = true; }

        var widths = CalculateEquationColumnWidths(CmToPoints(16));
        var layoutWorks = NormalizeEquationLayout("numbered") == "numbered" &&
                          NormalizeEquationLayout("display") == "numbered" &&
                          NormalizeEquationLayout("inline") == "inline" &&
                          IsSafeNumberedEquationBoundary('\r') &&
                          !IsSafeNumberedEquationBoundary('\a') &&
                          IsEquationSequenceCode(" SEQ EQU ") &&
                          IsEquationSequenceCode("SEQ EQU \\* ARABIC") &&
                          !IsEquationSequenceCode("SEQ TABLE") &&
                          NormalizeEquationSearchText("𝐸 = 𝑚𝑐²", matchCase: false) == "e=mc2" &&
                          Math.Abs(widths.Left - widths.Right) < 0.01f &&
                          Math.Abs(widths.Left + widths.Center + widths.Right - CmToPoints(16)) < 0.01f &&
                          widths.Center > widths.Left * 2;

        return quadratic.LinearText.Replace(" ", "").Contains("(-b±√(b^(2)-4ac))/(2a)", StringComparison.Ordinal) &&
               LatexEquationConverter.Convert("p^2c^2").LinearText == "p^(2) c^(2)" &&
               summation.LinearText.Contains("∑_(i=1)^(n)", StringComparison.Ordinal) &&
               matrix.LinearText.Contains("\\matrix(a&b@c&d)", StringComparison.Ordinal) &&
               quadratic.Features.Contains("fraction", StringComparer.Ordinal) &&
               quadratic.Features.Contains("radical", StringComparer.Ordinal) &&
               rejectedUnknownCommand &&
               layoutWorks &&
               RunEquationManagementSelfTest();
    }

    private static object InsertEquation(dynamic document, JsonElement args)
    {
        var request = ReadEquationRequest(args);
        var formula = request.Source;
        var requestedFormat = request.SourceFormat;
        var linearization = request.Linearization;

        var requestedLayout = GetOptionalString(args, "layout", "numbered").Trim().ToLowerInvariant();
        var layout = NormalizeEquationLayout(requestedLayout);
        var professional = GetOptionalBoolean(args, "professional", true);
        var shouldSave = GetOptionalBoolean(args, "save", true);

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? insertionRangeObject = null;
        object? selectionObject = null;
        var undoRecordStarted = false;
        var changesApplied = false;

        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: wstawienie równania");
            undoRecordStarted = true;

            insertionRangeObject = GetEquationInsertionRange(
                (object)document,
                args,
                out selectionObject,
                out var location);
            var numberFont = ReadEquationNumberFont(insertionRangeObject);
            changesApplied = true;
            var insertion = layout == "inline"
                ? InsertInlineEquation(
                    (object)document,
                    insertionRangeObject,
                    linearization.LinearText,
                    professional)
                : InsertNumberedEquation(
                    (object)document,
                    insertionRangeObject,
                    linearization.LinearText,
                    professional,
                    numberFont);

            VerifyProfessionalEquation(
                (object)document,
                insertion,
                linearization,
                professional);

            WordPerformance.Repaginate(document);
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoRecordStarted = false;
            if (shouldSave)
            {
                document.Save();
            }

            return new
            {
                document = (string)document.Name,
                action = "insert_equation",
                saved = (bool)document.Saved,
                details = new
                {
                    location,
                    layout,
                    requestedLayout,
                    sourceFormat = requestedFormat,
                    nativeFormat = "Office Math (OMath/OMML)",
                    wordLinearFormat = "UnicodeMath",
                    professional,
                    source = formula,
                    linearText = linearization.LinearText,
                    conversionFeatures = linearization.Features,
                    position = insertion.Start,
                    endPosition = insertion.End,
                    page = FindPageForPosition((object)document, insertion.Start, totalPages),
                    editable = true,
                    atomicUndoRecord = true,
                    container = insertion.Container,
                    table = insertion.TableNumber,
                    automaticNumbering = insertion.AutomaticNumbering,
                    sequenceIdentifier = insertion.AutomaticNumbering ? "EQU" : null,
                    equationNumber = insertion.EquationNumber,
                    columnWidthsCm = insertion.ColumnWidths is null
                        ? null
                        : new
                        {
                            left = PointsToCm(insertion.ColumnWidths.Left),
                            center = PointsToCm(insertion.ColumnWidths.Center),
                            right = PointsToCm(insertion.ColumnWidths.Right),
                        },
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
                $"Nie udało się bezpiecznie utworzyć natywnego równania Worda. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static string NormalizeEquationLayout(string value)
    {
        return value switch
        {
            "inline" => "inline",
            "numbered" or "display" => "numbered",
            _ => throw new ArgumentException(
                "layout musi mieć wartość inline, numbered albo display (alias numbered)."),
        };
    }

    private static EquationInsertionResult InsertInlineEquation(
        object documentObject,
        object insertionRangeObject,
        string linearText,
        bool professional)
    {
        dynamic document = documentObject;
        dynamic insertionRange = insertionRangeObject;
        object? equationTextRangeObject = null;
        object? equationsObject = null;
        object? addedRangeObject = null;
        object? addedEquationsObject = null;
        object? equationObject = null;
        object? equationRangeObject = null;
        try
        {
            var equationStart = (int)insertionRange.Start;
            insertionRange.Text = linearText;
            var equationEnd = equationStart + linearText.Length;
            equationTextRangeObject = document.Range(equationStart, equationEnd);
            equationObject = CreateNativeEquation(
                equationTextRangeObject,
                professional,
                out equationsObject,
                out addedRangeObject,
                out addedEquationsObject);
            equationRangeObject = ((dynamic)equationObject).Range;
            dynamic equationRange = equationRangeObject;
            return new EquationInsertionResult(
                (int)equationRange.Start,
                (int)equationRange.End,
                "inline",
                null,
                false,
                null,
                null);
        }
        finally
        {
            ReleaseCom(equationRangeObject);
            ReleaseCom(equationObject);
            ReleaseCom(addedEquationsObject);
            ReleaseCom(addedRangeObject);
            ReleaseCom(equationsObject);
            ReleaseCom(equationTextRangeObject);
        }
    }

    private static EquationInsertionResult InsertNumberedEquation(
        object documentObject,
        object insertionRangeObject,
        string linearText,
        bool professional,
        EquationNumberFont numberFont)
    {
        dynamic document = documentObject;
        dynamic insertionRange = insertionRangeObject;
        object? tableInsertionRangeObject = null;
        object? tablesObject = null;
        object? tableObject = null;
        object? bordersObject = null;
        object? rowsObject = null;
        object? tableRangeObject = null;
        object? leftCellObject = null;
        object? centerCellObject = null;
        object? rightCellObject = null;
        object? leftCellRangeObject = null;
        object? centerCellRangeObject = null;
        object? rightCellRangeObject = null;
        object? equationTextRangeObject = null;
        object? equationsObject = null;
        object? addedRangeObject = null;
        object? addedEquationsObject = null;
        object? equationObject = null;
        object? equationRangeObject = null;
        object? numberTextRangeObject = null;
        object? numberFieldRangeObject = null;
        object? fieldsObject = null;
        object? numberFieldObject = null;
        object? numberResultObject = null;
        try
        {
            var originalStart = (int)insertionRange.Start;
            var originalEnd = (int)insertionRange.End;
            var availableWidth = GetEquationAvailableWidth(documentObject, insertionRangeObject);
            var widths = CalculateEquationColumnWidths(availableWidth);
            var prefix = IsEquationParagraphBoundary(documentObject, originalStart, before: true)
                ? string.Empty
                : "\r";
            var suffix = IsEquationParagraphBoundary(documentObject, originalEnd, before: false)
                ? string.Empty
                : "\r";

            insertionRange.Text = prefix + suffix;
            var tablePosition = originalStart + prefix.Length;
            tableInsertionRangeObject = document.Range(tablePosition, tablePosition);
            tablesObject = document.Tables;
            tableObject = ((dynamic)tablesObject).Add((dynamic)tableInsertionRangeObject, 1, 3);
            dynamic table = tableObject;
            table.AutoFitBehavior(WdAutoFitFixed);
            table.AllowAutoFit = false;
            table.PreferredWidthType = WdPreferredWidthPoints;
            table.PreferredWidth = availableWidth;
            table.TopPadding = 0f;
            table.BottomPadding = 0f;
            table.LeftPadding = 0f;
            table.RightPadding = 0f;

            bordersObject = table.Borders;
            ((dynamic)bordersObject).Enable = 0;
            rowsObject = table.Rows;
            ((dynamic)rowsObject).Alignment = WdAlignRowLeft;
            ((dynamic)rowsObject).LeftIndent = 0f;
            ((dynamic)rowsObject).AllowBreakAcrossPages = 0;

            tableRangeObject = table.Range;
            dynamic tableRange = tableRangeObject;
            tableRange.ParagraphFormat.FirstLineIndent = 0f;
            tableRange.ParagraphFormat.LeftIndent = 0f;
            tableRange.ParagraphFormat.RightIndent = 0f;
            tableRange.ParagraphFormat.SpaceBefore = 0f;
            tableRange.ParagraphFormat.SpaceAfter = 0f;

            leftCellObject = table.Cell(1, 1);
            centerCellObject = table.Cell(1, 2);
            rightCellObject = table.Cell(1, 3);
            // Cell.SetWidth remains available even when Word temporarily
            // describes adjacent table grids as having mixed column widths.
            // The numbered block has exactly one row, so cell widths are also
            // the effective widths of its three visual columns.
            ((dynamic)leftCellObject).SetWidth(widths.Left, WdAdjustNone);
            ((dynamic)centerCellObject).SetWidth(widths.Center, WdAdjustNone);
            ((dynamic)rightCellObject).SetWidth(widths.Right, WdAdjustNone);
            ((dynamic)leftCellObject).VerticalAlignment = WdCellAlignVerticalCenter;
            ((dynamic)centerCellObject).VerticalAlignment = WdCellAlignVerticalCenter;
            ((dynamic)rightCellObject).VerticalAlignment = WdCellAlignVerticalCenter;
            leftCellRangeObject = ((dynamic)leftCellObject).Range;
            centerCellRangeObject = ((dynamic)centerCellObject).Range;
            rightCellRangeObject = ((dynamic)rightCellObject).Range;
            ((dynamic)leftCellRangeObject).ParagraphFormat.Alignment = WdAlignParagraphCenter;
            ((dynamic)centerCellRangeObject).ParagraphFormat.Alignment = WdAlignParagraphCenter;
            ((dynamic)rightCellRangeObject).ParagraphFormat.Alignment = WdAlignParagraphRight;

            var equationStart = (int)((dynamic)centerCellRangeObject).Start;
            equationTextRangeObject = document.Range(equationStart, equationStart);
            ((dynamic)equationTextRangeObject).Text = linearText;
            equationTextRangeObject = ReplaceComObject(
                equationTextRangeObject,
                document.Range(equationStart, equationStart + linearText.Length));
            equationObject = CreateNativeEquation(
                equationTextRangeObject,
                professional,
                out equationsObject,
                out addedRangeObject,
                out addedEquationsObject);
            equationRangeObject = ((dynamic)equationObject).Range;
            dynamic equationRange = equationRangeObject;
            equationRange.ParagraphFormat.Alignment = WdAlignParagraphCenter;
            equationRange.ParagraphFormat.FirstLineIndent = 0f;

            var numberStart = (int)((dynamic)rightCellRangeObject).Start;
            numberTextRangeObject = document.Range(numberStart, numberStart);
            ((dynamic)numberTextRangeObject).Text = "()";
            numberFieldRangeObject = document.Range(numberStart + 1, numberStart + 1);
            fieldsObject = document.Fields;
            numberFieldObject = ((dynamic)fieldsObject).Add(
                (dynamic)numberFieldRangeObject,
                WdFieldEmpty,
                "SEQ EQU",
                true);
            UpdateEquationSequenceFields(documentObject);
            numberResultObject = ((dynamic)numberFieldObject).Result;
            var equationNumber = (Convert.ToString(((dynamic)numberResultObject).Text) ?? string.Empty).Trim();
            ApplyEquationNumberFont(rightCellRangeObject, numberFont.Name, numberFont.Size);
            ((dynamic)rightCellRangeObject).ParagraphFormat.Alignment = WdAlignParagraphRight;
            ((dynamic)rightCellRangeObject).ParagraphFormat.FirstLineIndent = 0f;

            var tableNumber = FindTableNumber(documentObject, (int)tableRange.Start);
            return new EquationInsertionResult(
                (int)equationRange.Start,
                (int)equationRange.End,
                "borderless-table-1x3",
                tableNumber,
                true,
                equationNumber,
                widths);
        }
        finally
        {
            ReleaseCom(numberResultObject);
            ReleaseCom(numberFieldObject);
            ReleaseCom(fieldsObject);
            ReleaseCom(numberFieldRangeObject);
            ReleaseCom(numberTextRangeObject);
            ReleaseCom(equationRangeObject);
            ReleaseCom(equationObject);
            ReleaseCom(addedEquationsObject);
            ReleaseCom(addedRangeObject);
            ReleaseCom(equationsObject);
            ReleaseCom(equationTextRangeObject);
            ReleaseCom(rightCellRangeObject);
            ReleaseCom(centerCellRangeObject);
            ReleaseCom(leftCellRangeObject);
            ReleaseCom(rightCellObject);
            ReleaseCom(centerCellObject);
            ReleaseCom(leftCellObject);
            ReleaseCom(tableRangeObject);
            ReleaseCom(rowsObject);
            ReleaseCom(bordersObject);
            ReleaseCom(tableObject);
            ReleaseCom(tablesObject);
            ReleaseCom(tableInsertionRangeObject);
        }
    }

    private static EquationNumberFont ReadEquationNumberFont(object rangeObject)
    {
        object? fontObject = null;
        try
        {
            fontObject = ((dynamic)rangeObject).Font;
            dynamic font = fontObject;
            var name = Convert.ToString(font.Name) ?? "Times New Roman";
            var size = Convert.ToDouble(font.Size);
            if (string.IsNullOrWhiteSpace(name)) name = "Times New Roman";
            if (size <= 0 || size > 100) size = 12;
            return new EquationNumberFont(name, size);
        }
        finally
        {
            ReleaseCom(fontObject);
        }
    }

    private static void ApplyEquationNumberFont(object rangeObject, string fontName, double fontSize)
    {
        object? fontObject = null;
        try
        {
            fontObject = ((dynamic)rangeObject).Font;
            dynamic font = fontObject;
            ApplyFontFamily(fontObject, fontName);
            font.Size = (float)fontSize;
            font.Bold = 0;
            font.Italic = 0;
        }
        finally
        {
            ReleaseCom(fontObject);
        }
    }

    private static object CreateNativeEquation(
        object equationTextRangeObject,
        bool professional,
        out object? equationsObject,
        out object? addedRangeObject,
        out object? addedEquationsObject)
    {
        equationsObject = ((dynamic)equationTextRangeObject).OMaths;
        addedRangeObject = ((dynamic)equationsObject).Add((dynamic)equationTextRangeObject);
        addedEquationsObject = ((dynamic)addedRangeObject).OMaths;
        if ((int)((dynamic)addedEquationsObject).Count != 1)
        {
            throw new InvalidOperationException(
                "Word nie utworzył jednoznacznego natywnego obiektu równania.");
        }

        object equationObject = ((dynamic)addedEquationsObject).Item(1);
        if (professional)
        {
            ((dynamic)equationObject).BuildUp();
        }
        return equationObject;
    }

    private static void VerifyProfessionalEquation(
        object documentObject,
        EquationInsertionResult insertion,
        EquationLinearization linearization,
        bool professional)
    {
        if (!professional) return;

        dynamic document = documentObject;
        object? rangeObject = null;
        object? equationsObject = null;
        object? equationObject = null;
        object? equationRangeObject = null;
        object? functionsObject = null;
        try
        {
            rangeObject = document.Range(insertion.Start, insertion.End);
            equationsObject = ((dynamic)rangeObject).OMaths;
            if ((int)((dynamic)equationsObject).Count != 1)
            {
                throw new InvalidOperationException(
                    "Kontrola końcowa nie znalazła dokładnie jednego natywnego równania Worda.");
            }

            equationObject = ((dynamic)equationsObject).Item(1);
            equationRangeObject = ((dynamic)equationObject).Range;
            var visibleText = Convert.ToString(((dynamic)equationRangeObject).Text) ?? string.Empty;
            functionsObject = ((dynamic)equationObject).Functions;
            var functionCount = (int)((dynamic)functionsObject).Count;
            var requiresStructuredFunction = linearization.Features.Any(feature =>
                feature is "fraction" or "radical" or "matrix");

            if (requiresStructuredFunction && functionCount == 0)
            {
                throw new InvalidOperationException(
                    "Word nie zbudował wymaganej profesjonalnej struktury równania.");
            }
            if (linearization.Features.Contains("radical", StringComparer.Ordinal) &&
                visibleText.Contains("sqrt", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException(
                    "Word pozostawił komendę sqrt jako tekst zamiast utworzyć natywny pierwiastek.");
            }
        }
        finally
        {
            ReleaseCom(functionsObject);
            ReleaseCom(equationRangeObject);
            ReleaseCom(equationObject);
            ReleaseCom(equationsObject);
            ReleaseCom(rangeObject);
        }
    }

    private static float GetEquationAvailableWidth(object documentObject, object insertionRangeObject)
    {
        object? sectionsObject = null;
        object? sectionObject = null;
        object? pageSetupObject = null;
        object? columnsObject = null;
        try
        {
            sectionsObject = ((dynamic)insertionRangeObject).Sections;
            if ((int)((dynamic)sectionsObject).Count > 0)
            {
                sectionObject = ((dynamic)sectionsObject).Item(1);
                pageSetupObject = ((dynamic)sectionObject).PageSetup;
            }
            else
            {
                pageSetupObject = ((dynamic)documentObject).PageSetup;
            }
            dynamic pageSetup = pageSetupObject;
            var width = Convert.ToSingle(pageSetup.PageWidth) -
                        Convert.ToSingle(pageSetup.LeftMargin) -
                        Convert.ToSingle(pageSetup.RightMargin);
            columnsObject = pageSetup.TextColumns;
            dynamic columns = columnsObject;
            var columnCount = (int)columns.Count;
            for (var index = 1; index <= columnCount; index++)
            {
                object? columnObject = null;
                try
                {
                    columnObject = columns.Item(index);
                    width = Math.Min(width, Convert.ToSingle(((dynamic)columnObject).Width));
                }
                finally { ReleaseCom(columnObject); }
            }
            if (width < CmToPoints(6))
            {
                throw new InvalidOperationException(
                    "Obszar tekstu jest zbyt wąski dla numerowanego równania w tabeli 1×3.");
            }
            return width;
        }
        finally
        {
            ReleaseCom(columnsObject);
            ReleaseCom(pageSetupObject);
            ReleaseCom(sectionObject);
            ReleaseCom(sectionsObject);
        }
    }

    private static EquationColumnWidths CalculateEquationColumnWidths(float availableWidth)
    {
        var preferredSide = CmToPoints(1.5);
        var minimumSide = CmToPoints(1);
        var side = Math.Min(preferredSide, Math.Max(minimumSide, availableWidth * 0.12f));
        return new EquationColumnWidths(side, availableWidth - side * 2, side);
    }

    private static int FindTableNumber(object documentObject, int tableStart)
    {
        object? tablesObject = null;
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
                    if ((int)((dynamic)tableRangeObject).Start == tableStart) return index;
                }
                finally
                {
                    ReleaseCom(tableRangeObject);
                    ReleaseCom(tableObject);
                }
            }
            return (int)tables.Count;
        }
        finally
        {
            ReleaseCom(tablesObject);
        }
    }

    private static void UpdateEquationSequenceFields(object documentObject)
    {
        object? fieldsObject = null;
        try
        {
            fieldsObject = ((dynamic)documentObject).Fields;
            dynamic fields = fieldsObject;
            for (var index = 1; index <= (int)fields.Count; index++)
            {
                object? fieldObject = null;
                object? codeRangeObject = null;
                try
                {
                    fieldObject = fields.Item(index);
                    codeRangeObject = ((dynamic)fieldObject).Code;
                    var code = Convert.ToString(((dynamic)codeRangeObject).Text) ?? string.Empty;
                    if (IsEquationSequenceCode(code))
                    {
                        ((dynamic)fieldObject).Update();
                    }
                }
                finally
                {
                    ReleaseCom(codeRangeObject);
                    ReleaseCom(fieldObject);
                }
            }
        }
        finally
        {
            ReleaseCom(fieldsObject);
        }
    }

    private static bool IsEquationSequenceCode(string code)
    {
        return Regex.IsMatch(
            code,
            @"^\s*SEQ\s+EQU(?:\s|\\|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private static bool HasEquationSequenceField(object rangeObject)
    {
        object? fieldsObject = null;
        try
        {
            fieldsObject = ((dynamic)rangeObject).Fields;
            dynamic fields = fieldsObject;
            for (var fieldIndex = 1; fieldIndex <= (int)fields.Count; fieldIndex++)
            {
                object? fieldObject = null;
                object? codeObject = null;
                try
                {
                    fieldObject = fields.Item(fieldIndex);
                    codeObject = ((dynamic)fieldObject).Code;
                    var code = Convert.ToString(((dynamic)codeObject).Text) ?? string.Empty;
                    if (IsEquationSequenceCode(code)) return true;
                }
                finally
                {
                    ReleaseCom(codeObject);
                    ReleaseCom(fieldObject);
                }
            }
            return false;
        }
        finally
        {
            ReleaseCom(fieldsObject);
        }
    }

    private static object ReplaceComObject(object? previous, object replacement)
    {
        ReleaseCom(previous);
        return replacement;
    }

    private static object GetEquationInsertionRange(
        object documentObject,
        JsonElement args,
        out object? selectionObject,
        out string location)
    {
        location = GetOptionalString(args, "location", "selection").Trim().ToLowerInvariant();
        if (location is "before-text" or "after-text")
        {
            return GetFootnoteInsertionPoint(
                documentObject,
                args,
                out selectionObject,
                out location,
                out _);
        }

        var insertionRangeObject = GetInsertionPoint(
            documentObject,
            args,
            defaultLocation: "selection",
            out selectionObject,
            out location,
            out _);
        if (location != "end") return insertionRangeObject;

        var documentEndRangeObject = EnsureDocumentEndRangeOutsideTable(
            documentObject,
            insertionRangeObject);
        if (!ReferenceEquals(documentEndRangeObject, insertionRangeObject))
        {
            ReleaseCom(insertionRangeObject);
        }
        return documentEndRangeObject;
    }

    private static object EnsureDocumentEndRangeOutsideTable(
        object documentObject,
        object insertionRangeObject)
    {
        dynamic document = documentObject;
        object? tablesObject = null;
        object? contentObject = null;
        object? refreshedContentObject = null;
        try
        {
            tablesObject = ((dynamic)insertionRangeObject).Tables;
            if ((int)((dynamic)tablesObject).Count == 0)
            {
                return insertionRangeObject;
            }

            // Document.Content.InsertAfter appends beyond the complete main
            // story.  This is different from writing through the collapsed
            // end range, which still belongs to the final table cell in Word.
            contentObject = document.Content;
            ((dynamic)contentObject).InsertAfter("\r");
            refreshedContentObject = document.Content;
            var position = Math.Max(0, (int)((dynamic)refreshedContentObject).End - 1);
            return (object)document.Range(position, position);
        }
        finally
        {
            ReleaseCom(refreshedContentObject);
            ReleaseCom(contentObject);
            ReleaseCom(tablesObject);
        }
    }

    private static bool IsEquationParagraphBoundary(object documentObject, int position, bool before)
    {
        dynamic document = documentObject;
        object? contentObject = null;
        object? characterRangeObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentStart = (int)content.Start;
            var contentEnd = Math.Max(contentStart, (int)content.End - 1);
            if (before && position <= contentStart) return true;
            if (!before && position >= contentEnd) return true;

            var start = before ? position - 1 : position;
            characterRangeObject = document.Range(start, start + 1);
            var value = Convert.ToString(((dynamic)characterRangeObject).Text) ?? string.Empty;
            return value.Length == 0 || IsSafeNumberedEquationBoundary(value[0]);
        }
        finally
        {
            ReleaseCom(characterRangeObject);
            ReleaseCom(contentObject);
        }
    }

    private static bool IsSafeNumberedEquationBoundary(char value)
    {
        // U+0007 is Word's end-of-cell/end-of-row marker.  Although it is a
        // paragraph boundary for text, it is not a safe separator between two
        // adjacent tables: Word can merge the new table with the previous one
        // or reject Tables.Add.  Returning false makes the numbered-equation
        // inserter add a real paragraph before/after the new 1x3 table.
        return value is '\r' or '\f' or '\v';
    }
}

internal sealed record EquationInsertionResult(
    int Start,
    int End,
    string Container,
    int? TableNumber,
    bool AutomaticNumbering,
    string? EquationNumber,
    EquationColumnWidths? ColumnWidths);

internal sealed record EquationColumnWidths(float Left, float Center, float Right);

internal sealed record EquationNumberFont(string Name, double Size);

internal sealed record EquationLinearization(string LinearText, IReadOnlyList<string> Features);

internal static class LatexEquationConverter
{
    private static readonly Regex EnvironmentPattern = new(
        @"\\begin\{(?<environment>matrix|pmatrix|bmatrix|vmatrix|Vmatrix)\}(?<body>.*?)\\end\{\k<environment>\}",
        RegexOptions.Compiled | RegexOptions.CultureInvariant | RegexOptions.Singleline);

    private static readonly IReadOnlyDictionary<string, string> Symbols =
        new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["pm"] = "±", ["mp"] = "∓", ["times"] = "×", ["cdot"] = "·",
            ["div"] = "÷", ["neq"] = "≠", ["ne"] = "≠", ["le"] = "≤",
            ["leq"] = "≤", ["ge"] = "≥", ["geq"] = "≥", ["approx"] = "≈",
            ["equiv"] = "≡", ["sim"] = "∼", ["propto"] = "∝", ["to"] = "→",
            ["rightarrow"] = "→", ["leftarrow"] = "←", ["leftrightarrow"] = "↔",
            ["Rightarrow"] = "⇒", ["Leftarrow"] = "⇐", ["Leftrightarrow"] = "⇔",
            ["infty"] = "∞", ["partial"] = "∂", ["nabla"] = "∇", ["forall"] = "∀",
            ["exists"] = "∃", ["in"] = "∈", ["notin"] = "∉", ["subset"] = "⊂",
            ["subseteq"] = "⊆", ["supset"] = "⊃", ["supseteq"] = "⊇",
            ["cup"] = "∪", ["cap"] = "∩", ["emptyset"] = "∅", ["setminus"] = "∖",
            ["land"] = "∧", ["lor"] = "∨", ["neg"] = "¬", ["angle"] = "∠",
            ["perp"] = "⊥", ["parallel"] = "∥", ["ldots"] = "…", ["cdots"] = "⋯",
            ["vdots"] = "⋮", ["ddots"] = "⋱",
            ["alpha"] = "α", ["beta"] = "β", ["gamma"] = "γ", ["delta"] = "δ",
            ["epsilon"] = "ε", ["varepsilon"] = "ϵ", ["zeta"] = "ζ", ["eta"] = "η",
            ["theta"] = "θ", ["vartheta"] = "ϑ", ["iota"] = "ι", ["kappa"] = "κ",
            ["lambda"] = "λ", ["mu"] = "μ", ["nu"] = "ν", ["xi"] = "ξ",
            ["pi"] = "π", ["varpi"] = "ϖ", ["rho"] = "ρ", ["varrho"] = "ϱ",
            ["sigma"] = "σ", ["varsigma"] = "ς", ["tau"] = "τ", ["upsilon"] = "υ",
            ["phi"] = "φ", ["varphi"] = "ϕ", ["chi"] = "χ", ["psi"] = "ψ",
            ["omega"] = "ω", ["Gamma"] = "Γ", ["Delta"] = "Δ", ["Theta"] = "Θ",
            ["Lambda"] = "Λ", ["Xi"] = "Ξ", ["Pi"] = "Π", ["Sigma"] = "Σ",
            ["Upsilon"] = "Υ", ["Phi"] = "Φ", ["Psi"] = "Ψ", ["Omega"] = "Ω",
            ["sum"] = "∑", ["prod"] = "∏", ["coprod"] = "∐", ["int"] = "∫",
            ["iint"] = "∬", ["iiint"] = "∭", ["oint"] = "∮",
        };

    private static readonly HashSet<string> Functions = new(StringComparer.Ordinal)
    {
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
        "sinh", "cosh", "tanh", "log", "ln", "exp", "lim", "min", "max", "det",
        "gcd", "sup", "inf",
    };

    private static readonly IReadOnlyDictionary<string, string> Accents =
        new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["vec"] = "vec", ["hat"] = "hat", ["bar"] = "overbar",
            ["overline"] = "overbar", ["underline"] = "underbar",
            ["overbrace"] = "overbrace", ["underbrace"] = "underbrace",
            ["tilde"] = "tilde", ["dot"] = "dot", ["ddot"] = "ddot",
        };

    private static readonly HashSet<string> StyleCommands = new(StringComparer.Ordinal)
    {
        "mathrm", "mathbf", "mathit", "mathsf", "mathtt", "mathcal", "mathbb", "mathfrak",
    };

    internal static EquationLinearization Convert(string latex)
    {
        var normalized = StripMathDelimiters(latex);
        normalized = ExpandMatrixEnvironments(normalized);
        var parser = new Parser(normalized);
        var result = Regex.Replace(parser.ParseAll(), @"[ \t]+", " ").Trim();
        return new EquationLinearization(
            result,
            parser.Features.OrderBy(feature => feature, StringComparer.Ordinal).ToArray());
    }

    internal static string StripMathDelimiters(string value)
    {
        var result = value.Trim();
        if (result.StartsWith("$$", StringComparison.Ordinal) &&
            result.EndsWith("$$", StringComparison.Ordinal) && result.Length >= 4)
        {
            return result[2..^2].Trim();
        }
        if (result.StartsWith('$') && result.EndsWith('$') && result.Length >= 2)
        {
            return result[1..^1].Trim();
        }
        if ((result.StartsWith(@"\(", StringComparison.Ordinal) &&
             result.EndsWith(@"\)", StringComparison.Ordinal)) ||
            (result.StartsWith(@"\[", StringComparison.Ordinal) &&
             result.EndsWith(@"\]", StringComparison.Ordinal)))
        {
            return result[2..^2].Trim();
        }
        return result;
    }

    private static string ExpandMatrixEnvironments(string input)
    {
        var result = input;
        for (var pass = 0; pass < 10; pass++)
        {
            var changed = false;
            result = EnvironmentPattern.Replace(result, match =>
            {
                changed = true;
                var environment = match.Groups["environment"].Value;
                var matrix = @"\matrix{" + match.Groups["body"].Value + "}";
                return environment switch
                {
                    "bmatrix" => "[" + matrix + "]",
                    "vmatrix" => "|" + matrix + "|",
                    "Vmatrix" => "∥" + matrix + "∥",
                    _ => matrix,
                };
            });
            if (!changed) return result;
        }
        throw new ArgumentException("Zbyt głęboko zagnieżdżone środowiska macierzy LaTeX.");
    }

    private sealed class Parser
    {
        private readonly string _source;
        private int _index;

        internal Parser(string source)
        {
            _source = source;
        }

        internal HashSet<string> Features { get; } = new(StringComparer.Ordinal);

        internal string ParseAll()
        {
            var result = ParseUntil(null);
            if (_index != _source.Length)
            {
                throw new ArgumentException("Nie udało się odczytać całego wzoru LaTeX.");
            }
            return result;
        }

        private string ParseUntil(char? terminator)
        {
            var output = new StringBuilder();
            while (_index < _source.Length)
            {
                var current = _source[_index];
                if (terminator.HasValue && current == terminator.Value)
                {
                    _index++;
                    return output.ToString();
                }

                switch (current)
                {
                    case '\\':
                        output.Append(ParseCommand());
                        break;
                    case '{':
                        _index++;
                        output.Append('(').Append(ParseUntil('}')).Append(')');
                        break;
                    case '}':
                        throw new ArgumentException("Niespodziewany znak } we wzorze LaTeX.");
                    case '_':
                    case '^':
                        _index++;
                        output.Append(current).Append(ParseScriptArgument());
                        // Word needs a token boundary even after a parenthesized
                        // script; otherwise p^(2)c^(2) becomes p^((2)c^2).
                        if (_index < _source.Length && _source[_index] is not ('^' or '_' or '}')
                            && !char.IsWhiteSpace(_source[_index])) output.Append(' ');
                        break;
                    case '~':
                        _index++;
                        output.Append(' ');
                        break;
                    case '\r':
                    case '\n':
                    case '\t':
                        _index++;
                        output.Append(' ');
                        break;
                    default:
                        _index++;
                        output.Append(current);
                        break;
                }
            }

            if (terminator.HasValue)
            {
                throw new ArgumentException($"Brakuje zamykającego znaku {terminator.Value} we wzorze LaTeX.");
            }
            return output.ToString();
        }

        private string ParseCommand()
        {
            _index++;
            if (_index >= _source.Length) throw new ArgumentException("Wzór kończy się samotnym znakiem \\.");
            if (_source[_index] == '\\')
            {
                throw new ArgumentException("Separator wiersza \\\\ jest obsługiwany tylko wewnątrz macierzy.");
            }

            if (!char.IsLetter(_source[_index]))
            {
                var escaped = _source[_index++];
                return escaped switch
                {
                    ',' or ';' or ':' or ' ' => " ",
                    '!' => string.Empty,
                    '{' => "{", '}' => "}", '_' => "_", '%' => "%", '#' => "#",
                    '$' => "$", '&' => "&", '|' => "∥",
                    '(' or ')' or '[' or ']' => string.Empty,
                    _ => escaped.ToString(),
                };
            }

            var start = _index;
            while (_index < _source.Length && char.IsLetter(_source[_index])) _index++;
            var command = _source[start.._index];
            SkipWhitespace();

            if (Symbols.TryGetValue(command, out var symbol)) return symbol;
            if (Functions.Contains(command)) return command;
            if (command is "left" or "right" or "limits" or "nolimits" or
                "displaystyle" or "textstyle" or "scriptstyle" or "scriptscriptstyle" or
                "big" or "Big" or "bigg" or "Bigg")
            {
                if ((command is "left" or "right") && _index < _source.Length && _source[_index] == '.') _index++;
                return string.Empty;
            }
            if (command is "quad" or "qquad") return " ";
            if (command is "frac" or "dfrac" or "tfrac")
            {
                Features.Add("fraction");
                var numerator = ReadConvertedGroup(command);
                var denominator = ReadConvertedGroup(command);
                return $"({numerator})/({denominator})";
            }
            if (command == "sqrt")
            {
                Features.Add("radical");
                var degree = TryReadRawBracket();
                var radicand = ReadConvertedGroup(command);
                return degree is null
                    ? $"√({radicand})"
                    : $"√({new Parser(degree).ParseAll()}&{radicand})";
            }
            if (command == "matrix")
            {
                Features.Add("matrix");
                return ParseMatrix(ReadRawGroup(command));
            }
            if (command == "text")
            {
                Features.Add("text");
                var raw = ReadRawGroup(command).Replace("\"", "'", StringComparison.Ordinal);
                return "\"" + raw + "\"";
            }
            if (command == "operatorname")
            {
                return ReadRawGroup(command).Trim();
            }
            if (StyleCommands.Contains(command))
            {
                Features.Add("style-normalized");
                return ReadConvertedGroup(command);
            }
            if (Accents.TryGetValue(command, out var accent))
            {
                Features.Add("accent");
                return $"\\{accent}({ReadConvertedGroup(command)})";
            }

            throw new ArgumentException(
                $"LaTeX zawiera nieobsługiwaną komendę \\{command}. Użyj format=unicode-math albo uprość wzór.");
        }

        private string ParseScriptArgument()
        {
            SkipWhitespace();
            if (_index >= _source.Length) throw new ArgumentException("Brakuje argumentu indeksu we wzorze LaTeX.");
            if (_source[_index] == '{')
            {
                _index++;
                return "(" + ParseUntil('}') + ")";
            }
            if (_source[_index] == '\\') return "(" + ParseCommand() + ")";
            // UnicodeMath must delimit LaTeX's single-token scripts.
            return "(" + _source[_index++].ToString() + ")";
        }

        private string ReadConvertedGroup(string command)
        {
            SkipWhitespace();
            if (_index >= _source.Length || _source[_index] != '{')
            {
                throw new ArgumentException($"Komenda \\{command} wymaga argumentu w nawiasach {{ }}.");
            }
            _index++;
            return ParseUntil('}');
        }

        private string ReadRawGroup(string command)
        {
            SkipWhitespace();
            if (_index >= _source.Length || _source[_index] != '{')
            {
                throw new ArgumentException($"Komenda \\{command} wymaga argumentu w nawiasach {{ }}.");
            }
            _index++;
            var start = _index;
            var depth = 1;
            while (_index < _source.Length)
            {
                if (_source[_index] == '{') depth++;
                else if (_source[_index] == '}' && --depth == 0)
                {
                    var result = _source[start.._index];
                    _index++;
                    return result;
                }
                _index++;
            }
            throw new ArgumentException($"Nie zamknięto argumentu komendy \\{command}.");
        }

        private string? TryReadRawBracket()
        {
            SkipWhitespace();
            if (_index >= _source.Length || _source[_index] != '[') return null;
            _index++;
            var start = _index;
            var depth = 1;
            while (_index < _source.Length)
            {
                if (_source[_index] == '[') depth++;
                else if (_source[_index] == ']' && --depth == 0)
                {
                    var result = _source[start.._index];
                    _index++;
                    return result;
                }
                _index++;
            }
            throw new ArgumentException("Nie zamknięto opcjonalnego argumentu [ ] we wzorze LaTeX.");
        }

        private string ParseMatrix(string source)
        {
            var rows = new List<List<string>> { new() };
            var cell = new StringBuilder();
            var depth = 0;
            for (var index = 0; index < source.Length; index++)
            {
                var current = source[index];
                if (current == '{' || current == '[' || current == '(') depth++;
                else if (current == '}' || current == ']' || current == ')') depth = Math.Max(0, depth - 1);

                if (depth == 0 && current == '&')
                {
                    rows[^1].Add(ConvertMatrixCell(cell));
                    cell.Clear();
                    continue;
                }
                if (depth == 0 && current == '\\' && index + 1 < source.Length && source[index + 1] == '\\')
                {
                    rows[^1].Add(ConvertMatrixCell(cell));
                    rows.Add(new List<string>());
                    cell.Clear();
                    index++;
                    continue;
                }
                cell.Append(current);
            }
            rows[^1].Add(ConvertMatrixCell(cell));

            if (rows.Any(row => row.Count != rows[0].Count))
            {
                throw new ArgumentException("Wiersze macierzy LaTeX mają różną liczbę kolumn.");
            }
            return "(\\matrix(" + string.Join("@", rows.Select(row => string.Join("&", row))) + "))";
        }

        private string ConvertMatrixCell(StringBuilder cell)
        {
            var parser = new Parser(cell.ToString().Trim());
            var result = parser.ParseAll();
            Features.UnionWith(parser.Features);
            return result;
        }

        private void SkipWhitespace()
        {
            while (_index < _source.Length && char.IsWhiteSpace(_source[_index])) _index++;
        }
    }
}
