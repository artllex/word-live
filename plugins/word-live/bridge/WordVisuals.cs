using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private const int WdInlineShapePicture = 3;
    private const int WdInlineShapeLinkedPicture = 4;
    private const int MsoShapeTypeChart = 3;
    private const int MsoShapeTypeLinkedPicture = 11;
    private const int MsoShapeTypePicture = 13;
    private const int MaxRemoteImageBytes = 25 * 1024 * 1024;
    private const int XlAxisCategory = 1;
    private const int XlAxisValue = 2;
    private const int XlPrimary = 1;

    private sealed record VisualLocator(
        int Visual,
        string Collection,
        int NativeIndex,
        int Start,
        int End,
        string Kind,
        bool Floating);

    private sealed record ChartSeriesRequest(
        string Name,
        IReadOnlyList<double> Values,
        string? Color);

    private sealed record DownloadedImage(
        string Path,
        string SourceKind,
        string? SourceUrl,
        bool Temporary);

    internal static bool RunVisualSelfTest()
    {
        return ChartTypeId("column") == 51 &&
               ChartTypeId("line") == 4 &&
               LegendPositionId("bottom") == -4107 &&
               WrapTypeId("square") == 0 &&
               IsPrivateOrLocalAddress(IPAddress.Parse("127.0.0.1")) &&
               IsPrivateOrLocalAddress(IPAddress.Parse("192.168.1.1")) &&
               !IsPrivateOrLocalAddress(IPAddress.Parse("8.8.8.8"));
    }

    private static object ListVisuals(dynamic document, JsonElement args)
    {
        var page = ReadObjectPage(args);
        WordPerformance.Repaginate(document);
        var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
        var locators = ReadVisualLocators((object)document);
        var results = new List<object>();
        foreach (var locator in locators.Skip(page.Offset).Take(page.Limit))
        {
            object? visualObject = null;
            object? rangeObject = null;
            object? chartObject = null;
            try
            {
                visualObject = GetVisualObject((object)document, locator);
                dynamic visual = visualObject;
                rangeObject = locator.Collection == "inline" ? visual.Range : visual.Anchor;
                dynamic range = rangeObject;
                string? chartTitle = null;
                string? chartType = null;
                if (locator.Kind == "chart")
                {
                    chartObject = visual.Chart;
                    dynamic chart = chartObject;
                    chartType = ChartTypeName(Convert.ToInt32(chart.ChartType));
                    chartTitle = TryGetChartTitle(chart);
                }

                results.Add(new
                {
                    visual = locator.Visual,
                    kind = locator.Kind,
                    floating = locator.Floating,
                    start = locator.Start,
                    end = locator.End,
                    page = FindPageForPosition((object)document, locator.Start, totalPages),
                    widthCm = PointsToCm(SafeFormattingNumber(visual.Width, 0, 10_000)),
                    heightCm = PointsToCm(SafeFormattingNumber(visual.Height, 0, 10_000)),
                    alternativeText = SafeFormattingString(visual.AlternativeText),
                    title = SafeFormattingString(visual.Title),
                    alignment = AlignmentName(SafeFormattingInteger(range.ParagraphFormat.Alignment)),
                    wrap = ReadWrapName(visual, locator.Floating),
                    chartType,
                    chartTitle,
                });
            }
            finally
            {
                ReleaseCom(chartObject);
                ReleaseCom(rangeObject);
                ReleaseCom(visualObject);
            }
        }

        return new
        {
            document = (string)document.Name,
            count = locators.Count,
            offset = page.Offset, returned = results.Count,
            truncated = page.HasMore(locators.Count), nextOffset = page.NextOffset(locators.Count),
            images = locators.Count(item => item.Kind == "image"),
            charts = locators.Count(item => item.Kind == "chart"),
            visuals = results,
        };
    }

    private static object InsertImage(dynamic document, JsonElement args)
    {
        var source = GetRequiredString(args, "source").Trim();
        if (source.Length == 0) throw new ArgumentException("source nie może być pusty.");
        var widthCm = GetOptionalNullableDouble(args, "widthCm", 0.1, 100);
        var heightCm = GetOptionalNullableDouble(args, "heightCm", 0.1, 100);
        var lockAspectRatio = GetOptionalBoolean(args, "lockAspectRatio", true);
        var alignment = GetOptionalString(args, "alignment", "center").Trim().ToLowerInvariant();
        var wrap = GetOptionalString(args, "wrap", "inline").Trim().ToLowerInvariant();
        var alternativeText = GetOptionalNullableString(args, "alternativeText");
        var title = GetOptionalNullableString(args, "title");
        var academicBlock = GetOptionalBoolean(args, "academicBlock", true);
        var shouldSave = GetOptionalBoolean(args, "save", true);

        _ = AlignmentId(alignment);
        _ = WrapTypeId(wrap);

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? insertionRangeObject = null;
        object? selectionObject = null;
        object? insertedObject = null;
        DownloadedImage? image = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            image = ResolveImageSource(source);
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: wstawienie obrazu");
            undoStarted = true;

            insertionRangeObject = GetEquationInsertionRange((object)document, args, out selectionObject, out var location);
            if (academicBlock)
            {
                insertionRangeObject = ReplaceComObject(
                    insertionRangeObject,
                    PrepareVisualBlockInsertion((object)document, insertionRangeObject));
            }

            changed = true;
            object? inlineShapesObject = null;
            try
            {
                inlineShapesObject = document.InlineShapes;
                insertedObject = ((dynamic)inlineShapesObject).AddPicture(
                    image.Path,
                    false,
                    true,
                    (dynamic)insertionRangeObject);
            }
            finally
            {
                ReleaseCom(inlineShapesObject);
            }

            var insertedStart = GetVisualStart(insertedObject, floating: false);
            ApplyVisualFormatting(
                (object)document,
                ref insertedObject,
                ref insertedStart,
                ref wrap,
                widthCm,
                heightCm,
                lockAspectRatio,
                alignment,
                alternativeText,
                title,
                args);

            WordPerformance.Repaginate(document);
            var locator = FindVisualClosestTo((object)document, insertedStart, "image");
            VerifyVisualDimensions(insertedObject, widthCm, heightCm);

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "insert_image",
                saved = (bool)document.Saved,
                details = ReadVisualResult((object)document, locator, location, image.SourceKind, image.SourceUrl, verified: true),
            };
        }
        catch (Exception error)
        {
            RollBackVisualEdit(document, undoRecordObject, ref undoStarted, changed);
            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie wstawić obrazu. Operacja została wycofana i dokumentu nie zapisano. {error.Message}",
                error);
        }
        finally
        {
            if (image is { Temporary: true })
            {
                try { File.Delete(image.Path); } catch { }
            }
            ReleaseCom(insertedObject);
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object UpdateVisual(dynamic document, JsonElement args)
    {
        var visualIndex = GetRequiredInteger(args, "visual", 1, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var widthCm = GetOptionalNullableDouble(args, "widthCm", 0.1, 100);
        var heightCm = GetOptionalNullableDouble(args, "heightCm", 0.1, 100);
        var lockAspectRatio = GetOptionalBoolean(args, "lockAspectRatio", true);
        var alignment = GetOptionalNullableString(args, "alignment");
        var wrapArgument = GetOptionalNullableString(args, "wrap");
        var alternativeText = GetOptionalNullableString(args, "alternativeText");
        var title = GetOptionalNullableString(args, "title");
        var source = GetOptionalNullableString(args, "source");
        var shouldSave = GetOptionalBoolean(args, "save", true);

        if (alignment is not null) _ = AlignmentId(alignment);
        if (wrapArgument is not null) _ = WrapTypeId(wrapArgument);
        if (widthCm is null && heightCm is null && alignment is null && wrapArgument is null &&
            alternativeText is null && title is null && source is null && !HasCropArguments(args) &&
            !args.TryGetProperty("rotationDegrees", out _))
        {
            throw new ArgumentException("Podaj co najmniej jedną zmianę obiektu wizualnego.");
        }

        var locator = ResolveVisual((object)document, visualIndex, expectedStart);
        if (source is not null && locator.Kind != "image")
        {
            throw new ArgumentException("source można zmienić tylko dla obrazu, nie dla wykresu.");
        }

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? visualObject = null;
        DownloadedImage? replacement = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: modyfikacja obrazu lub wykresu");
            undoStarted = true;

            visualObject = GetVisualObject((object)document, locator);
            var start = locator.Start;
            string wrap = wrapArgument ?? ReadWrapName((dynamic)visualObject, locator.Floating);
            if (source is not null)
            {
                replacement = ResolveImageSource(source);
                var oldWidth = Convert.ToSingle(((dynamic)visualObject).Width);
                var oldHeight = Convert.ToSingle(((dynamic)visualObject).Height);
                var oldAlt = SafeFormattingString(((dynamic)visualObject).AlternativeText);
                var oldTitle = SafeFormattingString(((dynamic)visualObject).Title);
                ((dynamic)visualObject).Delete();
                ReleaseCom(visualObject);
                visualObject = null;
                object? rangeObject = null;
                object? inlineShapesObject = null;
                try
                {
                    rangeObject = document.Range(start, start);
                    inlineShapesObject = document.InlineShapes;
                    visualObject = ((dynamic)inlineShapesObject).AddPicture(replacement.Path, false, true, (dynamic)rangeObject);
                    ((dynamic)visualObject).Width = oldWidth;
                    ((dynamic)visualObject).Height = oldHeight;
                    if (oldAlt is not null) ((dynamic)visualObject).AlternativeText = oldAlt;
                    if (oldTitle is not null) ((dynamic)visualObject).Title = oldTitle;
                }
                finally
                {
                    ReleaseCom(inlineShapesObject);
                    ReleaseCom(rangeObject);
                }
            }

            changed = true;
            ApplyVisualFormatting(
                (object)document,
                ref visualObject,
                ref start,
                ref wrap,
                widthCm,
                heightCm,
                lockAspectRatio,
                alignment,
                alternativeText,
                title,
                args);

            WordPerformance.Repaginate(document);
            var updated = FindVisualClosestTo((object)document, start, locator.Kind);
            VerifyVisualDimensions(visualObject, widthCm, heightCm);
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "update_visual",
                saved = (bool)document.Saved,
                details = ReadVisualResult(
                    (object)document,
                    updated,
                    "existing",
                    replacement?.SourceKind,
                    replacement?.SourceUrl,
                    verified: true),
            };
        }
        catch (Exception error)
        {
            RollBackVisualEdit(document, undoRecordObject, ref undoStarted, changed);
            throw new InvalidOperationException(
                $"Nie udało się bezpiecznie zmodyfikować obiektu wizualnego. Operacja została wycofana. {error.Message}",
                error);
        }
        finally
        {
            if (replacement is { Temporary: true })
            {
                try { File.Delete(replacement.Path); } catch { }
            }
            ReleaseCom(visualObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object DeleteVisual(dynamic document, JsonElement args)
    {
        var visualIndex = GetRequiredInteger(args, "visual", 1, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var locator = ResolveVisual((object)document, visualIndex, expectedStart);
        object? visualObject = null;
        try
        {
            visualObject = GetVisualObject((object)document, locator);
            ((dynamic)visualObject).Delete();
            WordPerformance.Repaginate(document);
            return FinishEdit(document, args, "delete_visual", new
            {
                visual = visualIndex,
                locator.Kind,
                locator.Start,
                verified = !ReadVisualLocators((object)document).Any(item =>
                    item.Start == locator.Start && item.Kind == locator.Kind),
            });
        }
        finally
        {
            ReleaseCom(visualObject);
        }
    }

    private static object InsertChart(dynamic document, JsonElement args)
    {
        var chartType = GetOptionalString(args, "chartType", "column").Trim().ToLowerInvariant();
        var categories = GetRequiredStringArray(args, "categories");
        var series = GetRequiredChartSeries(args, categories.Count);
        var widthCm = GetOptionalNullableDouble(args, "widthCm", 1, 100) ?? 15;
        var heightCm = GetOptionalNullableDouble(args, "heightCm", 1, 100) ?? 9;
        var title = GetOptionalNullableString(args, "title");
        var showLegend = GetOptionalBoolean(args, "showLegend", series.Count > 1);
        var legendPosition = GetOptionalString(args, "legendPosition", "bottom");
        var xAxisTitle = GetOptionalNullableString(args, "xAxisTitle");
        var yAxisTitle = GetOptionalNullableString(args, "yAxisTitle");
        var shouldSave = GetOptionalBoolean(args, "save", true);

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? insertionRangeObject = null;
        object? selectionObject = null;
        object? inlineShapesObject = null;
        object? visualObject = null;
        object? chartObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: wstawienie wykresu");
            undoStarted = true;

            insertionRangeObject = GetEquationInsertionRange((object)document, args, out selectionObject, out var location);
            insertionRangeObject = ReplaceComObject(
                insertionRangeObject,
                PrepareVisualBlockInsertion((object)document, insertionRangeObject));
            inlineShapesObject = document.InlineShapes;
            changed = true;
            visualObject = ((dynamic)inlineShapesObject).AddChart2(
                -1,
                ChartTypeId(chartType),
                (dynamic)insertionRangeObject,
                true);
            dynamic visual = visualObject;
            visual.Width = CmToPoints(widthCm);
            visual.Height = CmToPoints(heightCm);
            visual.Range.ParagraphFormat.Alignment = WdAlignParagraphCenter;
            chartObject = visual.Chart;
            ApplyChartConfiguration(
                chartObject,
                chartType,
                categories,
                series,
                title,
                showLegend,
                legendPosition,
                xAxisTitle,
                yAxisTitle);

            WordPerformance.Repaginate(document);
            var start = GetVisualStart(visualObject, floating: false);
            var locator = FindVisualClosestTo((object)document, start, "chart");
            VerifyChart(chartObject, categories, series, chartType);
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "insert_chart",
                saved = (bool)document.Saved,
                details = new
                {
                    visual = locator.Visual,
                    locator.Start,
                    locator.End,
                    page = FindPageForPosition((object)document, locator.Start, GetDocumentPageCount((object)document, true)),
                    location,
                    chartType,
                    categories = categories.Count,
                    series = series.Count,
                    widthCm,
                    heightCm,
                    nativeEditableChart = true,
                    verified = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            RollBackVisualEdit(document, undoRecordObject, ref undoStarted, changed);
            throw new InvalidOperationException(
                "Nie udało się bezpiecznie utworzyć natywnego wykresu Worda. Operacja została wycofana.",
                error);
        }
        finally
        {
            ReleaseCom(chartObject);
            ReleaseCom(visualObject);
            ReleaseCom(inlineShapesObject);
            ReleaseCom(insertionRangeObject);
            ReleaseCom(selectionObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object GetChart(dynamic document, JsonElement args)
    {
        var visualIndex = GetRequiredInteger(args, "visual", 1, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var locator = ResolveVisual((object)document, visualIndex, expectedStart, "chart");
        object? visualObject = null;
        object? chartObject = null;
        try
        {
            visualObject = GetVisualObject((object)document, locator);
            chartObject = ((dynamic)visualObject).Chart;
            dynamic chart = chartObject;
            return new
            {
                document = (string)document.Name,
                visual = locator.Visual,
                locator.Start,
                locator.End,
                chartType = ChartTypeName(Convert.ToInt32(chart.ChartType)),
                title = TryGetChartTitle(chart),
                hasLegend = Convert.ToBoolean(chart.HasLegend),
                series = ReadChartSeries(chart),
                widthCm = PointsToCm(Convert.ToDouble(((dynamic)visualObject).Width)),
                heightCm = PointsToCm(Convert.ToDouble(((dynamic)visualObject).Height)),
            };
        }
        finally
        {
            ReleaseCom(chartObject);
            ReleaseCom(visualObject);
        }
    }

    private static object UpdateChart(dynamic document, JsonElement args)
    {
        var visualIndex = GetRequiredInteger(args, "visual", 1, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var locator = ResolveVisual((object)document, visualIndex, expectedStart, "chart");
        var chartType = GetOptionalNullableString(args, "chartType");
        var title = GetOptionalNullableString(args, "title");
        var showLegend = GetOptionalNullableBoolean(args, "showLegend");
        var legendPosition = GetOptionalNullableString(args, "legendPosition");
        var xAxisTitle = GetOptionalNullableString(args, "xAxisTitle");
        var yAxisTitle = GetOptionalNullableString(args, "yAxisTitle");
        var widthCm = GetOptionalNullableDouble(args, "widthCm", 1, 100);
        var heightCm = GetOptionalNullableDouble(args, "heightCm", 1, 100);
        var hasCategories = args.TryGetProperty("categories", out _);
        var hasSeries = args.TryGetProperty("series", out _);
        IReadOnlyList<string>? categories = hasCategories ? GetRequiredStringArray(args, "categories") : null;
        IReadOnlyList<ChartSeriesRequest>? series = hasSeries
            ? GetRequiredChartSeries(args, categories?.Count ?? throw new ArgumentException("Przy zmianie series podaj także categories."))
            : null;

        if (chartType is null && title is null && showLegend is null && legendPosition is null &&
            xAxisTitle is null && yAxisTitle is null && widthCm is null && heightCm is null &&
            categories is null && series is null)
        {
            throw new ArgumentException("Podaj co najmniej jedną zmianę wykresu.");
        }

        object? applicationObject = null;
        object? undoRecordObject = null;
        object? visualObject = null;
        object? chartObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: modyfikacja wykresu");
            undoStarted = true;
            visualObject = GetVisualObject((object)document, locator);
            chartObject = ((dynamic)visualObject).Chart;
            dynamic chart = chartObject;
            changed = true;
            var effectiveType = chartType ?? ChartTypeName(Convert.ToInt32(chart.ChartType)) ?? "column";
            if (chartType is not null) chart.ChartType = ChartTypeId(chartType);
            if (categories is not null && series is not null) ApplyChartSeries(chart, categories, series);
            ApplyChartAppearance(chart, title, showLegend, legendPosition, xAxisTitle, yAxisTitle);
            if (widthCm.HasValue) ((dynamic)visualObject).Width = CmToPoints(widthCm.Value);
            if (heightCm.HasValue) ((dynamic)visualObject).Height = CmToPoints(heightCm.Value);
            WordPerformance.Repaginate(document);
            VerifyChart(chartObject, categories, series, effectiveType);
            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (GetOptionalBoolean(args, "save", true)) document.Save();

            return new
            {
                document = (string)document.Name,
                action = "update_chart",
                saved = (bool)document.Saved,
                details = new
                {
                    visual = locator.Visual,
                    locator.Start,
                    chartType = ChartTypeName(Convert.ToInt32(chart.ChartType)),
                    title = TryGetChartTitle(chart),
                    series = ReadChartSeries(chart),
                    widthCm = PointsToCm(Convert.ToDouble(((dynamic)visualObject).Width)),
                    heightCm = PointsToCm(Convert.ToDouble(((dynamic)visualObject).Height)),
                    verified = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            RollBackVisualEdit(document, undoRecordObject, ref undoStarted, changed);
            throw new InvalidOperationException($"Nie udało się bezpiecznie zmodyfikować wykresu. Zmiany zostały wycofane. {error.Message}", error);
        }
        finally
        {
            ReleaseCom(chartObject);
            ReleaseCom(visualObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
        }
    }

    private static object PrepareVisualBlockInsertion(object documentObject, object insertionRangeObject)
    {
        dynamic document = documentObject;
        dynamic range = insertionRangeObject;
        var start = (int)range.Start;
        var end = (int)range.End;
        var prefix = IsEquationParagraphBoundary(documentObject, start, before: true) ? string.Empty : "\r";
        var suffix = IsEquationParagraphBoundary(documentObject, end, before: false) ? string.Empty : "\r";
        range.Text = prefix + suffix;
        return (object)document.Range(start + prefix.Length, start + prefix.Length);
    }

    private static void ApplyVisualFormatting(
        object documentObject,
        ref object? visualObject,
        ref int start,
        ref string wrap,
        double? widthCm,
        double? heightCm,
        bool lockAspectRatio,
        string? alignment,
        string? alternativeText,
        string? title,
        JsonElement args)
    {
        dynamic visual = visualObject ?? throw new InvalidOperationException("Brak obiektu wizualnego.");
        visual.LockAspectRatio = lockAspectRatio ? -1 : 0;
        if (widthCm.HasValue) SetVisualDimension(visual, "szerokość", "Width", widthCm.Value);
        if (heightCm.HasValue) SetVisualDimension(visual, "wysokość", "Height", heightCm.Value);
        if (alternativeText is not null) visual.AlternativeText = alternativeText;
        if (title is not null) visual.Title = title;
        if (args.TryGetProperty("rotationDegrees", out var rotationElement))
        {
            if (rotationElement.ValueKind != JsonValueKind.Number || !rotationElement.TryGetDouble(out var rotation) ||
                rotation < -360 || rotation > 360)
            {
                throw new ArgumentException("rotationDegrees musi być liczbą z zakresu -360–360.");
            }
            visual.Rotation = (float)rotation;
        }

        ApplyCrop(visual, args);
        var floating = !HasInlineRange(visual);
        if (wrap == "inline" && floating)
        {
            var replacement = (object)visual.ConvertToInlineShape();
            ReleaseCom(visualObject);
            visualObject = replacement;
            visual = replacement;
            floating = false;
        }
        else if (wrap != "inline" && !floating)
        {
            var replacement = (object)visual.ConvertToShape();
            ReleaseCom(visualObject);
            visualObject = replacement;
            visual = replacement;
            floating = true;
        }

        if (floating) visual.WrapFormat.Type = WrapTypeId(wrap);
        object? rangeObject = null;
        try
        {
            rangeObject = floating ? visual.Anchor : visual.Range;
            dynamic range = rangeObject;
            start = (int)range.Start;
            if (alignment is not null) range.ParagraphFormat.Alignment = AlignmentId(alignment);
        }
        finally
        {
            ReleaseCom(rangeObject);
        }
    }

    private static void SetVisualDimension(dynamic visual, string polishName, string propertyName, double valueCm)
    {
        var valuePoints = CmToPoints(valueCm);
        try
        {
            if (propertyName == "Width") visual.Width = valuePoints;
            else visual.Height = valuePoints;
        }
        catch (Exception error)
        {
            throw new InvalidOperationException(
                $"Word odrzucił ustawienie właściwości {propertyName} ({polishName} {valueCm:0.##} cm / {valuePoints:0.##} pt): {error.Message}",
                error);
        }
    }

    private static void ApplyCrop(dynamic visual, JsonElement args)
    {
        if (!HasCropArguments(args)) return;
        object? pictureFormatObject = null;
        try
        {
            pictureFormatObject = visual.PictureFormat;
            dynamic pictureFormat = pictureFormatObject;
            ApplyCropValue(pictureFormat, args, "cropLeftCm");
            ApplyCropValue(pictureFormat, args, "cropRightCm");
            ApplyCropValue(pictureFormat, args, "cropTopCm");
            ApplyCropValue(pictureFormat, args, "cropBottomCm");
        }
        finally
        {
            ReleaseCom(pictureFormatObject);
        }
    }

    private static bool HasCropArguments(JsonElement args) =>
        args.TryGetProperty("cropLeftCm", out _) || args.TryGetProperty("cropRightCm", out _) ||
        args.TryGetProperty("cropTopCm", out _) || args.TryGetProperty("cropBottomCm", out _);

    private static void ApplyCropValue(dynamic pictureFormat, JsonElement args, string name)
    {
        var value = GetOptionalNullableDouble(args, name, 0, 100);
        if (!value.HasValue) return;
        var points = CmToPoints(value.Value);
        switch (name)
        {
            case "cropLeftCm": pictureFormat.CropLeft = points; break;
            case "cropRightCm": pictureFormat.CropRight = points; break;
            case "cropTopCm": pictureFormat.CropTop = points; break;
            case "cropBottomCm": pictureFormat.CropBottom = points; break;
        }
    }

    private static IReadOnlyList<VisualLocator> ReadVisualLocators(object documentObject)
    {
        dynamic document = documentObject;
        var raw = new List<(string Collection, int NativeIndex, int Start, int End, string Kind, bool Floating)>();
        object? inlineShapesObject = null;
        object? shapesObject = null;
        try
        {
            inlineShapesObject = document.InlineShapes;
            dynamic inlineShapes = inlineShapesObject;
            for (var index = 1; index <= (int)inlineShapes.Count; index++)
            {
                object? itemObject = null;
                object? rangeObject = null;
                try
                {
                    itemObject = inlineShapes.Item(index);
                    dynamic item = itemObject;
                    var hasChart = TryHasChart(item);
                    var type = Convert.ToInt32(item.Type);
                    if (!hasChart && type is not (WdInlineShapePicture or WdInlineShapeLinkedPicture)) continue;
                    rangeObject = item.Range;
                    raw.Add(("inline", index, (int)((dynamic)rangeObject).Start, (int)((dynamic)rangeObject).End,
                        hasChart ? "chart" : "image", false));
                }
                finally
                {
                    ReleaseCom(rangeObject);
                    ReleaseCom(itemObject);
                }
            }

            shapesObject = document.Shapes;
            dynamic shapes = shapesObject;
            for (var index = 1; index <= (int)shapes.Count; index++)
            {
                object? itemObject = null;
                object? anchorObject = null;
                try
                {
                    itemObject = shapes.Item(index);
                    dynamic item = itemObject;
                    var hasChart = TryHasChart(item);
                    var type = Convert.ToInt32(item.Type);
                    if (!hasChart && type is not (MsoShapeTypePicture or MsoShapeTypeLinkedPicture)) continue;
                    anchorObject = item.Anchor;
                    raw.Add(("shape", index, (int)((dynamic)anchorObject).Start, (int)((dynamic)anchorObject).End,
                        hasChart || type == MsoShapeTypeChart ? "chart" : "image", true));
                }
                finally
                {
                    ReleaseCom(anchorObject);
                    ReleaseCom(itemObject);
                }
            }
        }
        finally
        {
            ReleaseCom(shapesObject);
            ReleaseCom(inlineShapesObject);
        }

        return raw.OrderBy(item => item.Start).ThenBy(item => item.Collection).ThenBy(item => item.NativeIndex)
            .Select((item, index) => new VisualLocator(
                index + 1, item.Collection, item.NativeIndex, item.Start, item.End, item.Kind, item.Floating))
            .ToArray();
    }

    private static VisualLocator ResolveVisual(
        object documentObject,
        int visual,
        int? expectedStart,
        string? expectedKind = null)
    {
        var locators = ReadVisualLocators(documentObject);
        if (visual > locators.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(visual), $"Dokument zawiera {locators.Count} obiektów wizualnych.");
        }
        var locator = locators[visual - 1];
        if (expectedStart.HasValue && locator.Start != expectedStart.Value)
        {
            throw new InvalidOperationException("Obiekt zmienił położenie od ostatniego odczytu. Ponownie wywołaj word_list_visuals.");
        }
        if (expectedKind is not null && locator.Kind != expectedKind)
        {
            throw new ArgumentException($"Obiekt {visual} ma typ {locator.Kind}, a wymagany jest {expectedKind}.");
        }
        return locator;
    }

    private static VisualLocator FindVisualClosestTo(object documentObject, int start, string kind)
    {
        return ReadVisualLocators(documentObject)
            .Where(item => item.Kind == kind)
            .OrderBy(item => Math.Abs(item.Start - start))
            .FirstOrDefault() ?? throw new InvalidOperationException("Nie odnaleziono utworzonego obiektu po zmianie.");
    }

    private static object GetVisualObject(object documentObject, VisualLocator locator)
    {
        dynamic document = documentObject;
        object? collectionObject = null;
        try
        {
            collectionObject = locator.Collection == "inline" ? document.InlineShapes : document.Shapes;
            return (object)((dynamic)collectionObject).Item(locator.NativeIndex);
        }
        finally
        {
            ReleaseCom(collectionObject);
        }
    }

    private static int GetVisualStart(object? visualObject, bool floating)
    {
        object? rangeObject = null;
        try
        {
            dynamic visual = visualObject ?? throw new InvalidOperationException("Brak obiektu wizualnego.");
            rangeObject = floating ? visual.Anchor : visual.Range;
            return (int)((dynamic)rangeObject).Start;
        }
        finally
        {
            ReleaseCom(rangeObject);
        }
    }

    private static object ReadVisualResult(
        object documentObject,
        VisualLocator locator,
        string location,
        string? sourceKind,
        string? sourceUrl,
        bool verified)
    {
        object? visualObject = null;
        try
        {
            visualObject = GetVisualObject(documentObject, locator);
            dynamic visual = visualObject;
            return new
            {
                visual = locator.Visual,
                locator.Kind,
                locator.Start,
                locator.End,
                page = FindPageForPosition(documentObject, locator.Start, GetDocumentPageCount(documentObject, true)),
                location,
                sourceKind,
                sourceUrl,
                widthCm = PointsToCm(Convert.ToDouble(visual.Width)),
                heightCm = PointsToCm(Convert.ToDouble(visual.Height)),
                floating = locator.Floating,
                wrap = ReadWrapName(visual, locator.Floating),
                alternativeText = SafeFormattingString(visual.AlternativeText),
                title = SafeFormattingString(visual.Title),
                embedded = true,
                verified,
                atomicUndoRecord = true,
            };
        }
        finally
        {
            ReleaseCom(visualObject);
        }
    }

    private static bool TryHasChart(dynamic visual)
    {
        try { return Convert.ToBoolean(visual.HasChart); }
        catch { return false; }
    }

    private static bool HasInlineRange(dynamic visual)
    {
        object? rangeObject = null;
        try
        {
            rangeObject = visual.Range;
            return rangeObject is not null;
        }
        catch { return false; }
        finally { ReleaseCom(rangeObject); }
    }

    private static string ReadWrapName(dynamic visual, bool floating)
    {
        if (!floating) return "inline";
        try
        {
            var type = Convert.ToInt32(visual.WrapFormat.Type);
            return type switch
            {
                0 => "square",
                1 => "tight",
                2 => "through",
                3 => "top-bottom",
                5 => "behind",
                6 => "in-front",
                _ => "square",
            };
        }
        catch { return "square"; }
    }

    private static int WrapTypeId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "inline" => -1,
        "square" => 0,
        "tight" => 1,
        "through" => 2,
        "top-bottom" => 3,
        "behind" => 5,
        "in-front" => 6,
        _ => throw new ArgumentException("wrap musi mieć wartość inline, square, tight, through, top-bottom, behind albo in-front."),
    };

    private static void VerifyVisualDimensions(object? visualObject, double? widthCm, double? heightCm)
    {
        dynamic visual = visualObject ?? throw new InvalidOperationException("Brak obiektu po zmianie.");
        if (widthCm.HasValue)
        {
            double? actual = PointsToCm(Convert.ToDouble(visual.Width));
            if (!actual.HasValue || Math.Abs(actual.Value - widthCm.Value) > 0.08)
                throw new InvalidOperationException($"Word ustawił szerokość {actual?.ToString("0.##") ?? "(brak)"} cm zamiast {widthCm.Value:0.##} cm.");
        }
        if (heightCm.HasValue)
        {
            double? actual = PointsToCm(Convert.ToDouble(visual.Height));
            if (!actual.HasValue || Math.Abs(actual.Value - heightCm.Value) > 0.08)
                throw new InvalidOperationException($"Word ustawił wysokość {actual?.ToString("0.##") ?? "(brak)"} cm zamiast {heightCm.Value:0.##} cm.");
        }
    }

    private static DownloadedImage ResolveImageSource(string source)
    {
        if (!Uri.TryCreate(source, UriKind.Absolute, out var uri) || uri.IsFile)
        {
            var path = Path.GetFullPath(source);
            if (!File.Exists(path)) throw new FileNotFoundException("Nie znaleziono pliku obrazu.", path);
            return new DownloadedImage(path, "local-file", null, false);
        }
        if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException("Obrazy internetowe muszą używać adresu HTTPS.");
        }
        return DownloadRemoteImage(uri);
    }

    private static DownloadedImage DownloadRemoteImage(Uri initialUri)
    {
        using var handler = new HttpClientHandler { AllowAutoRedirect = false, AutomaticDecompression = DecompressionMethods.All };
        using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(20) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("WordLive/0.1");
        var current = initialUri;
        for (var redirect = 0; redirect <= 5; redirect++)
        {
            ValidateRemoteUri(current);
            using var response = client.GetAsync(current, HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult();
            if ((int)response.StatusCode is >= 300 and < 400)
            {
                var location = response.Headers.Location ?? throw new InvalidOperationException("Przekierowanie obrazu nie zawiera adresu docelowego.");
                current = location.IsAbsoluteUri ? location : new Uri(current, location);
                continue;
            }
            response.EnsureSuccessStatusCode();
            var mediaType = response.Content.Headers.ContentType?.MediaType?.ToLowerInvariant();
            var extension = mediaType switch
            {
                "image/jpeg" => ".jpg",
                "image/png" => ".png",
                "image/gif" => ".gif",
                "image/bmp" => ".bmp",
                "image/tiff" => ".tif",
                _ => throw new InvalidOperationException("Adres nie zwrócił obsługiwanego rastrowego typu obrazu JPEG, PNG, GIF, BMP lub TIFF."),
            };
            var declaredLength = response.Content.Headers.ContentLength;
            if (declaredLength.HasValue && declaredLength.Value > MaxRemoteImageBytes)
                throw new InvalidOperationException("Obraz internetowy przekracza limit 25 MB.");

            var tempPath = Path.Combine(Path.GetTempPath(), $"word-live-{Guid.NewGuid():N}{extension}");
            try
            {
                using var input = response.Content.ReadAsStream();
                using var output = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                var buffer = new byte[81_920];
                long total = 0;
                while (true)
                {
                    var read = input.Read(buffer, 0, buffer.Length);
                    if (read == 0) break;
                    total += read;
                    if (total > MaxRemoteImageBytes) throw new InvalidOperationException("Obraz internetowy przekracza limit 25 MB.");
                    output.Write(buffer, 0, read);
                }
                if (total == 0) throw new InvalidOperationException("Pobrany obraz jest pusty.");
                return new DownloadedImage(tempPath, "https", current.GetLeftPart(UriPartial.Path), true);
            }
            catch
            {
                try { File.Delete(tempPath); } catch { }
                throw;
            }
        }
        throw new InvalidOperationException("Obraz przekroczył limit pięciu przekierowań HTTP.");
    }

    private static void ValidateRemoteUri(Uri uri)
    {
        if (!uri.IsAbsoluteUri || !string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) ||
            string.IsNullOrWhiteSpace(uri.Host) || !string.IsNullOrEmpty(uri.UserInfo))
        {
            throw new ArgumentException("Nieprawidłowy publiczny adres HTTPS obrazu.");
        }
        var addresses = Dns.GetHostAddressesAsync(uri.DnsSafeHost).GetAwaiter().GetResult();
        if (addresses.Length == 0 || addresses.Any(IsPrivateOrLocalAddress))
        {
            throw new InvalidOperationException("Adres obrazu prowadzi do hosta lokalnego, prywatnego lub zastrzeżonego.");
        }
    }

    private static bool IsPrivateOrLocalAddress(IPAddress address)
    {
        if (IPAddress.IsLoopback(address)) return true;
        if (address.AddressFamily == AddressFamily.InterNetworkV6)
        {
            if (address.IsIPv4MappedToIPv6) return IsPrivateOrLocalAddress(address.MapToIPv4());
            var ipv6 = address.GetAddressBytes();
            return address.IsIPv6LinkLocal || address.IsIPv6SiteLocal || address.IsIPv6Multicast ||
                   address.Equals(IPAddress.IPv6Any) || address.Equals(IPAddress.IPv6None) ||
                   (ipv6[0] & 0xfe) == 0xfc;
        }
        var bytes = address.GetAddressBytes();
        return bytes[0] is 0 or 10 or 127 ||
               bytes[0] >= 224 ||
               (bytes[0] == 100 && bytes[1] is >= 64 and <= 127) ||
               (bytes[0] == 169 && bytes[1] == 254) ||
               (bytes[0] == 172 && bytes[1] is >= 16 and <= 31) ||
               (bytes[0] == 192 && (bytes[1] == 0 || bytes[1] == 168)) ||
               (bytes[0] == 198 && (bytes[1] == 18 || bytes[1] == 19 || bytes[1] == 51)) ||
               (bytes[0] == 203 && bytes[1] == 0 && bytes[2] == 113);
    }

    private static int ChartTypeId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "column" => 51,
        "column-stacked" => 52,
        "bar" => 57,
        "bar-stacked" => 58,
        "line" => 4,
        "line-markers" => 65,
        "pie" => 5,
        "doughnut" => -4120,
        "area" => 1,
        "scatter" => -4169,
        _ => throw new ArgumentException("Nieobsługiwany chartType."),
    };

    private static string? ChartTypeName(int value) => value switch
    {
        51 => "column",
        52 => "column-stacked",
        57 => "bar",
        58 => "bar-stacked",
        4 => "line",
        65 => "line-markers",
        5 => "pie",
        -4120 => "doughnut",
        1 => "area",
        -4169 => "scatter",
        _ => null,
    };

    private static int LegendPositionId(string value) => value.Trim().ToLowerInvariant() switch
    {
        "bottom" => -4107,
        "left" => -4131,
        "right" => -4152,
        "top" => -4160,
        _ => throw new ArgumentException("legendPosition musi mieć wartość bottom, left, right albo top."),
    };

    private static void ApplyChartConfiguration(
        object chartObject,
        string chartType,
        IReadOnlyList<string> categories,
        IReadOnlyList<ChartSeriesRequest> series,
        string? title,
        bool showLegend,
        string legendPosition,
        string? xAxisTitle,
        string? yAxisTitle)
    {
        dynamic chart = chartObject;
        chart.ChartType = ChartTypeId(chartType);
        ApplyChartSeries(chart, categories, series);
        ApplyChartAppearance(chart, title, showLegend, legendPosition, xAxisTitle, yAxisTitle);
    }

    private static void ApplyChartSeries(
        dynamic chart,
        IReadOnlyList<string> categories,
        IReadOnlyList<ChartSeriesRequest> series)
    {
        object? collectionObject = null;
        try
        {
            collectionObject = chart.SeriesCollection();
            dynamic collection = collectionObject;
            // Keep at least the requested series alive. Word can leave an existing
            // chart's SeriesCollection detached from its category storage after the
            // last series is deleted; a subsequently created series then reports an
            // empty XValues array. Resize the collection in place instead.
            for (var index = (int)collection.Count; index > series.Count; index--)
            {
                object? oldSeriesObject = null;
                try
                {
                    oldSeriesObject = collection.Item(index);
                    ((dynamic)oldSeriesObject).Delete();
                }
                finally { ReleaseCom(oldSeriesObject); }
            }

            while ((int)collection.Count < series.Count)
            {
                object? addedSeriesObject = null;
                try
                {
                    addedSeriesObject = collection.NewSeries();
                }
                finally { ReleaseCom(addedSeriesObject); }
            }

            for (var index = 0; index < series.Count; index++)
            {
                var request = series[index];
                object? seriesObject = null;
                try
                {
                    seriesObject = collection.Item(index + 1);
                    dynamic item = seriesObject;
                    item.Name = request.Name;
                    // Preserve the native SAFEARRAY element types. Word/Excel may ignore
                    // category labels marshalled as object[] and fall back to 1, 2, 3….
                    item.XValues = categories.ToArray();
                    item.Values = request.Values.ToArray();
                    if (request.Color is not null) ApplySeriesColor(item, request.Color);
                }
                finally { ReleaseCom(seriesObject); }
            }
        }
        finally { ReleaseCom(collectionObject); }
    }

    private static void ApplySeriesColor(dynamic series, string color)
    {
        object? formatObject = null;
        object? fillObject = null;
        object? lineObject = null;
        object? fillColorObject = null;
        object? lineColorObject = null;
        try
        {
            formatObject = series.Format;
            fillObject = ((dynamic)formatObject).Fill;
            lineObject = ((dynamic)formatObject).Line;
            ((dynamic)fillObject).Solid();
            fillColorObject = ((dynamic)fillObject).ForeColor;
            lineColorObject = ((dynamic)lineObject).ForeColor;
            ((dynamic)fillColorObject).RGB = ParseHexColor(color, "series.color");
            ((dynamic)lineColorObject).RGB = ParseHexColor(color, "series.color");
        }
        finally
        {
            ReleaseCom(lineColorObject);
            ReleaseCom(fillColorObject);
            ReleaseCom(lineObject);
            ReleaseCom(fillObject);
            ReleaseCom(formatObject);
        }
    }

    private static void ApplyChartAppearance(
        dynamic chart,
        string? title,
        bool? showLegend,
        string? legendPosition,
        string? xAxisTitle,
        string? yAxisTitle)
    {
        if (title is not null)
        {
            chart.HasTitle = title.Length > 0;
            if (title.Length > 0) chart.ChartTitle.Text = title;
        }
        if (showLegend.HasValue) chart.HasLegend = showLegend.Value;
        if ((showLegend ?? Convert.ToBoolean(chart.HasLegend)) && legendPosition is not null)
            chart.Legend.Position = LegendPositionId(legendPosition!);
        if (xAxisTitle is not null) ApplyAxisTitle(chart, XlAxisCategory, xAxisTitle);
        if (yAxisTitle is not null) ApplyAxisTitle(chart, XlAxisValue, yAxisTitle);
    }

    private static void ApplyAxisTitle(dynamic chart, int axisType, string title)
    {
        object? axisObject = null;
        try
        {
            axisObject = chart.Axes(axisType, XlPrimary);
            dynamic axis = axisObject;
            axis.HasTitle = title.Length > 0;
            if (title.Length > 0) axis.AxisTitle.Text = title;
        }
        finally { ReleaseCom(axisObject); }
    }

    private static string? TryGetChartTitle(dynamic chart)
    {
        try { return Convert.ToBoolean(chart.HasTitle) ? SafeFormattingString(chart.ChartTitle.Text) : null; }
        catch { return null; }
    }

    private static IReadOnlyList<object> ReadChartSeries(dynamic chart)
    {
        object? collectionObject = null;
        var result = new List<object>();
        try
        {
            collectionObject = chart.SeriesCollection();
            dynamic collection = collectionObject;
            for (var index = 1; index <= (int)collection.Count; index++)
            {
                object? seriesObject = null;
                try
                {
                    seriesObject = collection.Item(index);
                    dynamic series = seriesObject;
                    result.Add(new
                    {
                        series = index,
                        name = SafeFormattingString(series.Name),
                        values = ConvertComArray(series.Values),
                        categories = ConvertComArray(series.XValues),
                    });
                }
                finally { ReleaseCom(seriesObject); }
            }
            return result;
        }
        finally { ReleaseCom(collectionObject); }
    }

    private static IReadOnlyList<object?> ConvertComArray(object? value)
    {
        if (value is Array array) return array.Cast<object?>().ToArray();
        return value is null ? Array.Empty<object?>() : new object?[] { value };
    }

    private static void VerifyChart(
        object chartObject,
        IReadOnlyList<string>? expectedCategories,
        IReadOnlyList<ChartSeriesRequest>? expectedSeries,
        string expectedType)
    {
        dynamic chart = chartObject;
        var actualType = ChartTypeName(Convert.ToInt32(chart.ChartType));
        if (!string.Equals(actualType, expectedType, StringComparison.Ordinal))
            throw new InvalidOperationException("Word utworzył inny typ wykresu niż zamówiony.");
        var actualSeries = ReadChartSeries(chartObject);
        if (expectedSeries is null || expectedCategories is null) return;
        if (actualSeries.Count != expectedSeries.Count)
            throw new InvalidOperationException($"Word utworzył {actualSeries.Count} serii wykresu zamiast {expectedSeries.Count}.");

        for (var seriesIndex = 0; seriesIndex < expectedSeries.Count; seriesIndex++)
        {
            dynamic actual = actualSeries[seriesIndex];
            var actualCategories = (IReadOnlyList<object?>)actual.categories;
            var actualValues = (IReadOnlyList<object?>)actual.values;
            var requested = expectedSeries[seriesIndex];
            if (actualCategories.Count != expectedCategories.Count)
                throw new InvalidOperationException(
                    $"Seria {seriesIndex + 1} ma {actualCategories.Count} kategorii zamiast {expectedCategories.Count}.");
            if (actualValues.Count != requested.Values.Count)
                throw new InvalidOperationException(
                    $"Seria {seriesIndex + 1} ma {actualValues.Count} wartości zamiast {requested.Values.Count}.");
            for (var index = 0; index < expectedCategories.Count; index++)
            {
                var actualCategory = Convert.ToString(actualCategories[index], System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
                if (!string.Equals(actualCategory, expectedCategories[index], StringComparison.Ordinal))
                    throw new InvalidOperationException(
                        $"Word zapisał kategorię „{actualCategory}” zamiast „{expectedCategories[index]}” w serii {seriesIndex + 1}.");
                var actualValue = Convert.ToDouble(actualValues[index], System.Globalization.CultureInfo.InvariantCulture);
                if (Math.Abs(actualValue - requested.Values[index]) > 0.000001)
                    throw new InvalidOperationException(
                        $"Word zapisał wartość {actualValue} zamiast {requested.Values[index]} w serii {seriesIndex + 1}.");
            }
        }
    }

    private static IReadOnlyList<string> GetRequiredStringArray(JsonElement args, string name)
    {
        if (!args.TryGetProperty(name, out var element) || element.ValueKind != JsonValueKind.Array)
            throw new ArgumentException($"{name} musi być tablicą tekstów.");
        var result = new List<string>();
        foreach (var item in element.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.String || string.IsNullOrWhiteSpace(item.GetString()))
                throw new ArgumentException($"Każdy element {name} musi być niepustym tekstem.");
            result.Add(item.GetString()!);
        }
        if (result.Count == 0) throw new ArgumentException($"{name} nie może być puste.");
        return result;
    }

    private static IReadOnlyList<ChartSeriesRequest> GetRequiredChartSeries(JsonElement args, int categoryCount)
    {
        if (!args.TryGetProperty("series", out var element) || element.ValueKind != JsonValueKind.Array)
            throw new ArgumentException("series musi być tablicą serii wykresu.");
        var result = new List<ChartSeriesRequest>();
        foreach (var item in element.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object) throw new ArgumentException("Każda seria musi być obiektem.");
            var name = GetRequiredString(item, "name").Trim();
            if (!item.TryGetProperty("values", out var valuesElement) || valuesElement.ValueKind != JsonValueKind.Array)
                throw new ArgumentException("Każda seria musi zawierać tablicę values.");
            var values = new List<double>();
            foreach (var value in valuesElement.EnumerateArray())
            {
                if (value.ValueKind != JsonValueKind.Number || !value.TryGetDouble(out var number) ||
                    double.IsNaN(number) || double.IsInfinity(number))
                    throw new ArgumentException("Wartości serii muszą być skończonymi liczbami.");
                values.Add(number);
            }
            if (values.Count != categoryCount)
                throw new ArgumentException($"Seria „{name}” musi mieć {categoryCount} wartości.");
            var color = item.TryGetProperty("color", out var colorElement) && colorElement.ValueKind == JsonValueKind.String
                ? colorElement.GetString()
                : null;
            if (color is not null) _ = ParseHexColor(color, "series.color");
            result.Add(new ChartSeriesRequest(name, values, color));
        }
        if (result.Count == 0) throw new ArgumentException("series nie może być puste.");
        return result;
    }

    private static void RollBackVisualEdit(dynamic document, object? undoRecordObject, ref bool undoStarted, bool changed)
    {
        if (undoStarted)
        {
            try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
            undoStarted = false;
        }
        if (changed)
        {
            try { document.Undo(1); } catch { }
        }
    }

    private static IReadOnlyList<AcademicProtectedRange> ReadAcademicVisualProtectedRanges(object documentObject)
    {
        dynamic document = documentObject;
        var ranges = new List<AcademicProtectedRange>();
        foreach (var locator in ReadVisualLocators(documentObject))
        {
            object? rangeObject = null;
            object? paragraphsObject = null;
            object? paragraphObject = null;
            object? paragraphRangeObject = null;
            try
            {
                rangeObject = document.Range(locator.Start, Math.Max(locator.Start, locator.End));
                paragraphsObject = ((dynamic)rangeObject).Paragraphs;
                if ((int)((dynamic)paragraphsObject).Count > 0)
                {
                    paragraphObject = ((dynamic)paragraphsObject).Item(1);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    ranges.Add(new AcademicProtectedRange(
                        (int)((dynamic)paragraphRangeObject).Start,
                        (int)((dynamic)paragraphRangeObject).End));
                }
            }
            finally
            {
                ReleaseCom(paragraphRangeObject);
                ReleaseCom(paragraphObject);
                ReleaseCom(paragraphsObject);
                ReleaseCom(rangeObject);
            }
        }
        ranges.AddRange(ReadCaptions(documentObject).Select(item => new AcademicProtectedRange(item.Start, item.End)));
        return ranges;
    }
}
