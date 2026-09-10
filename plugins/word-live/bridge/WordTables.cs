using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int MaxTableRows = 500;
    private const int MaxTableColumns = 100;
    private const int MaxTableCells = 20_000;

    internal static bool RunTableSelfTest()
    {
        using var json = JsonDocument.Parse("{\"data\":[[\"Pytanie\",\"Odpowiedź\"],[\"2+2\",4]]}");
        var data = ReadTableData(json.RootElement, "data", required: true);
        ValidateDataFits(data, 2, 2);
        return RunObjectPagingSelfTest() && data.Count == 2 &&
               data[1][1] == "4" &&
               StripCellMarkers("test\r\a") == "test" &&
               ParseHexColor("#112233", "testColor") == PythonSyntax.Rgb(0x11, 0x22, 0x33);
    }

    private static object ListTables(dynamic document, JsonElement args)
    {
        var page = ReadObjectPage(args);
        object? tablesObject = null;
        var results = new List<object>();
        try
        {
            tablesObject = document.Tables;
            dynamic tables = tablesObject;
            var count = (int)tables.Count;
            foreach (var index in page.Indexes(count))
            {
                object? tableObject = null;
                try
                {
                    tableObject = tables.Item(index);
                    dynamic table = tableObject;
                    var (rows, columns) = GetTableDimensions((object)table);
                    var preview = new List<List<string?>>();
                    for (var row = 1; row <= Math.Min(rows, 3); row++)
                    {
                        var values = new List<string?>();
                        for (var column = 1; column <= Math.Min(columns, 3); column++)
                        {
                            values.Add(TryReadCell((object)table, row, column, out _));
                        }
                        preview.Add(values);
                    }

                    results.Add(new
                    {
                        table = index,
                        rows,
                        columns,
                        preview,
                    });
                }
                finally
                {
                    ReleaseCom(tableObject);
                }
            }

            return new
            {
                document = (string)document.Name,
                count,
                offset = page.Offset, returned = results.Count,
                truncated = page.HasMore(count), nextOffset = page.NextOffset(count),
                tables = results,
            };
        }
        finally
        {
            ReleaseCom(tablesObject);
        }
    }

    private static object GetTableData(dynamic document, JsonElement args)
    {
        var tableIndex = GetRequiredInteger(args, "table", 1, int.MaxValue);
        var maxCells = GetOptionalInteger(args, "maxCells", 500, 1, 5_000);
        object? tableObject = null;
        try
        {
            tableObject = GetTableObject(document, tableIndex);
            dynamic table = tableObject;
            var (rows, columns) = GetTableDimensions((object)table);
            var data = new List<List<string?>>();
            var inaccessibleCells = 0;
            var readCells = 0;

            for (var row = 1; row <= rows && readCells < maxCells; row++)
            {
                var values = new List<string?>();
                for (var column = 1; column <= columns && readCells < maxCells; column++)
                {
                    var value = TryReadCell((object)table, row, column, out var inaccessible);
                    if (inaccessible) inaccessibleCells++;
                    values.Add(value);
                    readCells++;
                }
                data.Add(values);
            }

            return new
            {
                document = (string)document.Name,
                table = tableIndex,
                rows,
                columns,
                data,
                truncated = readCells < rows * columns,
                inaccessibleCells,
            };
        }
        finally
        {
            ReleaseCom(tableObject);
        }
    }

    private static object InsertTable(dynamic document, JsonElement args)
    {
        var rows = GetRequiredInteger(args, "rows", 1, MaxTableRows);
        var columns = GetRequiredInteger(args, "columns", 1, MaxTableColumns);
        ValidateCellCount(rows, columns);
        var location = GetOptionalString(args, "location", "end");
        var headerRow = GetOptionalBoolean(args, "headerRow", false);
        var autofit = GetOptionalString(args, "autofit", "window");
        var data = ReadTableData(args, "data", required: false);
        ValidateDataFits(data, rows, columns);

        object? contentObject = null;
        object? selectionObject = null;
        object? insertionRangeObject = null;
        object? prefixRangeObject = null;
        object? tablesObject = null;
        object? tableObject = null;

        try
        {
            int insertionPoint;
            switch (location)
            {
                case "start":
                    insertionPoint = 0;
                    insertionRangeObject = document.Range(insertionPoint, insertionPoint);
                    break;

                case "end":
                    contentObject = document.Content;
                    dynamic content = contentObject;
                    insertionPoint = Math.Max(0, (int)content.End - 1);
                    if (StripFinalParagraph((string)content.Text).Length > 0)
                    {
                        prefixRangeObject = document.Range(insertionPoint, insertionPoint);
                        ((dynamic)prefixRangeObject).Text = "\r";
                        insertionPoint++;
                    }
                    insertionRangeObject = document.Range(insertionPoint, insertionPoint);
                    break;

                case "selection":
                    selectionObject = GetDocumentSelection(document);
                    insertionRangeObject = ((dynamic)selectionObject).Range;
                    ((dynamic)insertionRangeObject).Collapse(1); // wdCollapseStart
                    break;

                default:
                    throw new ArgumentException("location musi mieć wartość start, end albo selection.");
            }

            tablesObject = document.Tables;
            dynamic tables = tablesObject;
            tableObject = tables.Add((dynamic)insertionRangeObject, rows, columns);
            dynamic table = tableObject;
            FillTableData((object)table, data, 1, 1, expand: false);
            ApplyTableFormattingCore(
                (object)table,
                headerRow,
                borders: true,
                autofit,
                alignment: null,
                headerBackground: "#D9EAF7",
                headerTextColor: "#1F2937",
                fontName: null,
                fontSize: null);

            return FinishEdit(document, args, "insert_table", new
            {
                rows,
                columns,
                location,
                headerRow,
                autofit,
            });
        }
        finally
        {
            ReleaseCom(tableObject);
            ReleaseCom(tablesObject);
            ReleaseCom(prefixRangeObject);
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
            ReleaseCom(contentObject);
        }
    }

    private static object SetTableCell(dynamic document, JsonElement args)
    {
        var tableIndex = GetRequiredInteger(args, "table", 1, int.MaxValue);
        var row = GetRequiredInteger(args, "row", 1, MaxTableRows);
        var column = GetRequiredInteger(args, "column", 1, MaxTableColumns);
        var text = GetRequiredString(args, "text");
        object? tableObject = null;
        try
        {
            tableObject = GetTableObject(document, tableIndex);
            dynamic table = tableObject;
            EnsureCellExists((object)table, row, column);
            WriteCell((object)table, row, column, text);
            return FinishEdit(document, args, "set_table_cell", new { table = tableIndex, row, column });
        }
        finally
        {
            ReleaseCom(tableObject);
        }
    }

    private static object SetTableData(dynamic document, JsonElement args)
    {
        var tableIndex = GetRequiredInteger(args, "table", 1, int.MaxValue);
        var startRow = GetOptionalInteger(args, "startRow", 1, 1, MaxTableRows);
        var startColumn = GetOptionalInteger(args, "startColumn", 1, 1, MaxTableColumns);
        var expand = GetOptionalBoolean(args, "expand", true);
        var headerRow = GetOptionalBoolean(args, "headerRow", false);
        var data = ReadTableData(args, "data", required: true);
        if (data.Count == 0 || data.All(row => row.Count == 0))
        {
            throw new ArgumentException("data musi zawierać co najmniej jedną komórkę.");
        }

        var dataColumns = data.Max(row => row.Count);
        var requiredRows = startRow + data.Count - 1;
        var requiredColumns = startColumn + dataColumns - 1;
        ValidateCellCount(requiredRows, requiredColumns);

        object? tableObject = null;
        try
        {
            tableObject = GetTableObject(document, tableIndex);
            dynamic table = tableObject;
            FillTableData((object)table, data, startRow, startColumn, expand);
            if (headerRow)
            {
                ApplyTableFormattingCore(
                    (object)table,
                    headerRow: true,
                    borders: null,
                    autofit: null,
                    alignment: null,
                    headerBackground: "#D9EAF7",
                    headerTextColor: "#1F2937",
                    fontName: null,
                    fontSize: null);
            }

            var (rows, columns) = GetTableDimensions((object)table);
            return FinishEdit(document, args, "set_table_data", new
            {
                table = tableIndex,
                startRow,
                startColumn,
                writtenRows = data.Count,
                writtenColumns = dataColumns,
                rows,
                columns,
            });
        }
        finally
        {
            ReleaseCom(tableObject);
        }
    }

    private static object ChangeTableStructure(dynamic document, JsonElement args)
    {
        var tableIndex = GetRequiredInteger(args, "table", 1, int.MaxValue);
        var operation = GetRequiredString(args, "operation");
        var count = GetOptionalInteger(args, "count", 1, 1, 100);
        object? tableObject = null;
        try
        {
            tableObject = GetTableObject(document, tableIndex);
            dynamic table = tableObject;

            switch (operation)
            {
                case "add_row":
                    AddRows((object)table, count);
                    break;

                case "delete_row":
                    DeleteRows((object)table, GetRequiredInteger(args, "row", 1, MaxTableRows), count);
                    break;

                case "add_column":
                    AddColumns((object)table, count);
                    break;

                case "delete_column":
                    DeleteColumns((object)table, GetRequiredInteger(args, "column", 1, MaxTableColumns), count);
                    break;

                case "merge_cells":
                    MergeCells(
                        (object)table,
                        GetRequiredInteger(args, "row", 1, MaxTableRows),
                        GetRequiredInteger(args, "column", 1, MaxTableColumns),
                        GetRequiredInteger(args, "endRow", 1, MaxTableRows),
                        GetRequiredInteger(args, "endColumn", 1, MaxTableColumns));
                    break;

                case "split_cell":
                    SplitCell(
                        (object)table,
                        GetRequiredInteger(args, "row", 1, MaxTableRows),
                        GetRequiredInteger(args, "column", 1, MaxTableColumns),
                        GetOptionalInteger(args, "splitRows", 1, 1, 50),
                        GetOptionalInteger(args, "splitColumns", 1, 1, 50));
                    break;

                case "delete_table":
                    table.Delete();
                    return FinishEdit(document, args, "change_table_structure", new
                    {
                        table = tableIndex,
                        operation,
                        deleted = true,
                    });

                default:
                    throw new ArgumentException(
                        "operation musi mieć wartość add_row, delete_row, add_column, delete_column, merge_cells, split_cell albo delete_table.");
            }

            var (rows, columns) = GetTableDimensions((object)table);
            return FinishEdit(document, args, "change_table_structure", new
            {
                table = tableIndex,
                operation,
                rows,
                columns,
            });
        }
        finally
        {
            ReleaseCom(tableObject);
        }
    }

    private static object FormatTable(dynamic document, JsonElement args)
    {
        var tableIndex = GetRequiredInteger(args, "table", 1, int.MaxValue);
        var headerRow = GetOptionalNullableBoolean(args, "headerRow");
        var borders = GetOptionalNullableBoolean(args, "borders");
        var autofit = GetOptionalNullableString(args, "autofit");
        var alignment = GetOptionalNullableString(args, "alignment");
        var headerBackground = GetOptionalNullableString(args, "headerBackground");
        var headerTextColor = GetOptionalNullableString(args, "headerTextColor");
        var fontName = GetOptionalNullableString(args, "fontName");
        var fontSize = GetOptionalNullableDouble(args, "fontSize", 1, 200);

        object? tableObject = null;
        try
        {
            tableObject = GetTableObject(document, tableIndex);
            dynamic table = tableObject;
            ApplyTableFormattingCore(
                (object)table,
                headerRow,
                borders,
                autofit,
                alignment,
                headerBackground,
                headerTextColor,
                fontName,
                fontSize);

            var (rows, columns) = GetTableDimensions((object)table);
            return FinishEdit(document, args, "format_table", new { table = tableIndex, rows, columns });
        }
        finally
        {
            ReleaseCom(tableObject);
        }
    }

    private static object GetTableObject(dynamic document, int tableIndex)
    {
        object? tablesObject = null;
        try
        {
            tablesObject = document.Tables;
            dynamic tables = tablesObject;
            var count = (int)tables.Count;
            if (tableIndex < 1 || tableIndex > count)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(tableIndex),
                    $"Tabela {tableIndex} nie istnieje. Dokument zawiera {count} tabel.");
            }
            return (object)tables.Item(tableIndex);
        }
        finally
        {
            ReleaseCom(tablesObject);
        }
    }

    private static (int Rows, int Columns) GetTableDimensions(dynamic table)
    {
        object? rowsObject = null;
        object? columnsObject = null;
        try
        {
            rowsObject = table.Rows;
            columnsObject = table.Columns;
            return ((int)((dynamic)rowsObject).Count, (int)((dynamic)columnsObject).Count);
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(
                "Nie można jednoznacznie odczytać wymiarów tabeli. Tabela może zawierać nieregularne scalone komórki.",
                error);
        }
        finally
        {
            ReleaseCom(columnsObject);
            ReleaseCom(rowsObject);
        }
    }

    private static string? TryReadCell(dynamic table, int row, int column, out bool inaccessible)
    {
        object? cellObject = null;
        object? rangeObject = null;
        try
        {
            cellObject = table.Cell(row, column);
            rangeObject = ((dynamic)cellObject).Range;
            var text = (string)((dynamic)rangeObject).Text;
            inaccessible = false;
            return StripCellMarkers(text);
        }
        catch (COMException)
        {
            inaccessible = true;
            return null;
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(cellObject);
        }
    }

    private static void WriteCell(dynamic table, int row, int column, string text)
    {
        object? cellObject = null;
        object? rangeObject = null;
        try
        {
            cellObject = table.Cell(row, column);
            rangeObject = ((dynamic)cellObject).Range;
            ((dynamic)rangeObject).Text = NormalizeForWord(text);
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(
                $"Nie można zapisać komórki ({row}, {column}). Może należeć do nieregularnie scalonego obszaru.",
                error);
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(cellObject);
        }
    }

    private static void EnsureCellExists(dynamic table, int row, int column)
    {
        var (rows, columns) = GetTableDimensions((object)table);
        if (row > rows || column > columns)
        {
            throw new ArgumentOutOfRangeException(
                "cell",
                $"Komórka ({row}, {column}) nie istnieje. Tabela ma rozmiar {rows}×{columns}.");
        }
    }

    private static void FillTableData(
        dynamic table,
        IReadOnlyList<IReadOnlyList<string>> data,
        int startRow,
        int startColumn,
        bool expand)
    {
        if (data.Count == 0) return;
        var dataColumns = data.Max(row => row.Count);
        if (dataColumns == 0) return;
        var requiredRows = startRow + data.Count - 1;
        var requiredColumns = startColumn + dataColumns - 1;

        var (rows, columns) = GetTableDimensions((object)table);
        if ((requiredRows > rows || requiredColumns > columns) && !expand)
        {
            throw new ArgumentException(
                $"Dane nie mieszczą się w tabeli {rows}×{columns}. Włącz expand albo podaj mniejszy zakres.");
        }
        if (expand)
        {
            if (requiredRows > rows) AddRows((object)table, requiredRows - rows);
            if (requiredColumns > columns) AddColumns((object)table, requiredColumns - columns);
        }

        for (var rowOffset = 0; rowOffset < data.Count; rowOffset++)
        {
            for (var columnOffset = 0; columnOffset < data[rowOffset].Count; columnOffset++)
            {
                WriteCell((object)table, startRow + rowOffset, startColumn + columnOffset, data[rowOffset][columnOffset]);
            }
        }
    }

    private static void AddRows(dynamic table, int count)
    {
        object? rowsObject = null;
        try
        {
            var (currentRows, currentColumns) = GetTableDimensions((object)table);
            ValidateCellCount(currentRows + count, currentColumns);
            rowsObject = table.Rows;
            dynamic rows = rowsObject;
            for (var index = 0; index < count; index++)
            {
                object? addedRowObject = null;
                try { addedRowObject = rows.Add(); }
                finally { ReleaseCom(addedRowObject); }
            }
        }
        catch (COMException error)
        {
            throw new InvalidOperationException("Nie można dodać wiersza do tej tabeli.", error);
        }
        finally
        {
            ReleaseCom(rowsObject);
        }
    }

    private static void AddColumns(dynamic table, int count)
    {
        object? columnsObject = null;
        try
        {
            var (currentRows, currentColumns) = GetTableDimensions((object)table);
            ValidateCellCount(currentRows, currentColumns + count);
            columnsObject = table.Columns;
            dynamic columns = columnsObject;
            for (var index = 0; index < count; index++)
            {
                object? addedColumnObject = null;
                try { addedColumnObject = columns.Add(); }
                finally { ReleaseCom(addedColumnObject); }
            }
        }
        catch (COMException error)
        {
            throw new InvalidOperationException("Nie można dodać kolumny do tej tabeli.", error);
        }
        finally
        {
            ReleaseCom(columnsObject);
        }
    }

    private static void DeleteRows(dynamic table, int row, int count)
    {
        object? rowsObject = null;
        try
        {
            rowsObject = table.Rows;
            dynamic rows = rowsObject;
            var currentCount = (int)rows.Count;
            if (row + count - 1 > currentCount)
            {
                throw new ArgumentOutOfRangeException(nameof(row), "Zakres usuwanych wierszy wykracza poza tabelę.");
            }
            if (count >= currentCount)
            {
                throw new ArgumentException("Nie można usunąć wszystkich wierszy tą operacją. Użyj operation: delete_table.");
            }
            for (var index = 0; index < count; index++)
            {
                object? rowObject = null;
                try
                {
                    rowObject = rows.Item(row);
                    ((dynamic)rowObject).Delete();
                }
                finally
                {
                    ReleaseCom(rowObject);
                }
            }
        }
        finally
        {
            ReleaseCom(rowsObject);
        }
    }

    private static void DeleteColumns(dynamic table, int column, int count)
    {
        object? columnsObject = null;
        try
        {
            columnsObject = table.Columns;
            dynamic columns = columnsObject;
            var currentCount = (int)columns.Count;
            if (column + count - 1 > currentCount)
            {
                throw new ArgumentOutOfRangeException(nameof(column), "Zakres usuwanych kolumn wykracza poza tabelę.");
            }
            if (count >= currentCount)
            {
                throw new ArgumentException("Nie można usunąć wszystkich kolumn tą operacją. Użyj operation: delete_table.");
            }
            for (var index = 0; index < count; index++)
            {
                object? columnObject = null;
                try
                {
                    columnObject = columns.Item(column);
                    ((dynamic)columnObject).Delete();
                }
                finally
                {
                    ReleaseCom(columnObject);
                }
            }
        }
        finally
        {
            ReleaseCom(columnsObject);
        }
    }

    private static void MergeCells(dynamic table, int row, int column, int endRow, int endColumn)
    {
        EnsureCellExists((object)table, row, column);
        EnsureCellExists((object)table, endRow, endColumn);
        if (endRow < row || endColumn < column)
        {
            throw new ArgumentException("Końcowa komórka scalania musi znajdować się poniżej lub na prawo od początkowej.");
        }

        object? firstCellObject = null;
        object? lastCellObject = null;
        try
        {
            firstCellObject = table.Cell(row, column);
            lastCellObject = table.Cell(endRow, endColumn);
            ((dynamic)firstCellObject).Merge((dynamic)lastCellObject);
        }
        finally
        {
            ReleaseCom(lastCellObject);
            ReleaseCom(firstCellObject);
        }
    }

    private static void SplitCell(dynamic table, int row, int column, int splitRows, int splitColumns)
    {
        EnsureCellExists((object)table, row, column);
        object? cellObject = null;
        try
        {
            cellObject = table.Cell(row, column);
            ((dynamic)cellObject).Split(splitRows, splitColumns);
        }
        finally
        {
            ReleaseCom(cellObject);
        }
    }

    private static void ApplyTableFormattingCore(
        dynamic table,
        bool? headerRow,
        bool? borders,
        string? autofit,
        string? alignment,
        string? headerBackground,
        string? headerTextColor,
        string? fontName,
        double? fontSize)
    {
        if (borders.HasValue)
        {
            object? bordersObject = null;
            try
            {
                bordersObject = table.Borders;
                ((dynamic)bordersObject).Enable = borders.Value ? 1 : 0;
            }
            finally
            {
                ReleaseCom(bordersObject);
            }
        }

        if (autofit is not null)
        {
            var behavior = autofit switch
            {
                "fixed" => 0,
                "content" => 1,
                "window" => 2,
                _ => throw new ArgumentException("autofit musi mieć wartość fixed, content albo window."),
            };
            table.AutoFitBehavior(behavior);
        }

        if (alignment is not null)
        {
            var alignmentValue = alignment switch
            {
                "left" => 0,
                "center" => 1,
                "right" => 2,
                _ => throw new ArgumentException("alignment musi mieć wartość left, center albo right."),
            };
            object? rowsObject = null;
            try
            {
                rowsObject = table.Rows;
                ((dynamic)rowsObject).Alignment = alignmentValue;
            }
            finally
            {
                ReleaseCom(rowsObject);
            }
        }

        if (fontName is not null || fontSize.HasValue)
        {
            object? rangeObject = null;
            try
            {
                rangeObject = table.Range;
                dynamic range = rangeObject;
                if (fontName is not null) range.Font.Name = fontName;
                if (fontSize.HasValue) range.Font.Size = fontSize.Value;
            }
            finally
            {
                ReleaseCom(rangeObject);
            }
        }

        if (headerRow.HasValue)
        {
            object? rowsObject = null;
            object? rowObject = null;
            object? rangeObject = null;
            object? shadingObject = null;
            try
            {
                rowsObject = table.Rows;
                rowObject = ((dynamic)rowsObject).Item(1);
                dynamic row = rowObject;
                row.HeadingFormat = headerRow.Value ? -1 : 0;
                rangeObject = row.Range;
                dynamic range = rangeObject;
                range.Font.Bold = headerRow.Value ? -1 : 0;
                if (headerRow.Value)
                {
                    range.Font.Color = ParseHexColor(headerTextColor ?? "#1F2937", "headerTextColor");
                    shadingObject = range.Shading;
                    ((dynamic)shadingObject).BackgroundPatternColor =
                        ParseHexColor(headerBackground ?? "#D9EAF7", "headerBackground");
                }
            }
            finally
            {
                ReleaseCom(shadingObject);
                ReleaseCom(rangeObject);
                ReleaseCom(rowObject);
                ReleaseCom(rowsObject);
            }
        }
    }

    private static List<IReadOnlyList<string>> ReadTableData(JsonElement args, string name, bool required)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var dataElement))
        {
            if (required) throw new ArgumentException($"Brak wymaganego pola: {name}.");
            return new List<IReadOnlyList<string>>();
        }
        if (dataElement.ValueKind != JsonValueKind.Array)
        {
            throw new ArgumentException($"{name} musi być tablicą wierszy.");
        }

        var data = new List<IReadOnlyList<string>>();
        foreach (var rowElement in dataElement.EnumerateArray())
        {
            if (rowElement.ValueKind != JsonValueKind.Array)
            {
                throw new ArgumentException($"Każdy wiersz {name} musi być tablicą komórek.");
            }
            var row = new List<string>();
            foreach (var cellElement in rowElement.EnumerateArray())
            {
                row.Add(JsonCellToString(cellElement));
            }
            data.Add(row);
        }
        return data;
    }

    private static string JsonCellToString(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.String => value.GetString() ?? string.Empty,
            JsonValueKind.Null => string.Empty,
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            JsonValueKind.Number => value.GetRawText(),
            _ => value.GetRawText(),
        };
    }

    private static int GetRequiredInteger(JsonElement args, string name, int minimum, int maximum)
    {
        if (args.ValueKind != JsonValueKind.Object ||
            !args.TryGetProperty(name, out var value) ||
            value.ValueKind != JsonValueKind.Number ||
            !value.TryGetInt32(out var result))
        {
            throw new ArgumentException($"Brak wymaganego pola całkowitego: {name}.");
        }
        if (result < minimum || result > maximum)
        {
            throw new ArgumentOutOfRangeException(name, $"{name} musi należeć do zakresu {minimum}–{maximum}.");
        }
        return result;
    }

    private static int GetOptionalInteger(JsonElement args, string name, int fallback, int minimum, int maximum)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return fallback;
        if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out var result))
        {
            throw new ArgumentException($"{name} musi być liczbą całkowitą.");
        }
        if (result < minimum || result > maximum)
        {
            throw new ArgumentOutOfRangeException(name, $"{name} musi należeć do zakresu {minimum}–{maximum}.");
        }
        return result;
    }

    private static bool? GetOptionalNullableBoolean(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return null;
        if (value.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            throw new ArgumentException($"{name} musi być wartością logiczną.");
        }
        return value.GetBoolean();
    }

    private static string? GetOptionalNullableString(JsonElement args, string name)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return null;
        if (value.ValueKind != JsonValueKind.String)
        {
            throw new ArgumentException($"{name} musi być tekstem.");
        }
        var result = value.GetString()?.Trim();
        return string.IsNullOrEmpty(result) ? null : result;
    }

    private static double? GetOptionalNullableDouble(JsonElement args, string name, double minimum, double maximum)
    {
        if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var value)) return null;
        if (value.ValueKind != JsonValueKind.Number || !value.TryGetDouble(out var result))
        {
            throw new ArgumentException($"{name} musi być liczbą.");
        }
        if (result < minimum || result > maximum)
        {
            throw new ArgumentOutOfRangeException(name, $"{name} musi należeć do zakresu {minimum}–{maximum}.");
        }
        return result;
    }

    private static void ValidateDataFits(IReadOnlyList<IReadOnlyList<string>> data, int rows, int columns)
    {
        if (data.Count > rows || data.Any(row => row.Count > columns))
        {
            throw new ArgumentException("data zawiera więcej wierszy lub kolumn niż tworzona tabela.");
        }
    }

    private static void ValidateCellCount(int rows, int columns)
    {
        if (rows < 1 || rows > MaxTableRows || columns < 1 || columns > MaxTableColumns || rows * columns > MaxTableCells)
        {
            throw new ArgumentOutOfRangeException(
                "tableSize",
                $"Tabela może mieć najwyżej {MaxTableRows} wierszy, {MaxTableColumns} kolumn i {MaxTableCells} komórek.");
        }
    }

    private static int ParseHexColor(string value, string name)
    {
        if (value.Length != 7 || value[0] != '#' ||
            !int.TryParse(value[1..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
        {
            throw new ArgumentException($"{name} musi mieć format #RRGGBB.");
        }
        var red = (rgb >> 16) & 0xFF;
        var green = (rgb >> 8) & 0xFF;
        var blue = rgb & 0xFF;
        return PythonSyntax.Rgb(red, green, blue);
    }

    private static string StripCellMarkers(string text)
    {
        if (text.EndsWith('\a')) text = text[..^1];
        if (text.EndsWith('\r')) text = text[..^1];
        return text;
    }
}
