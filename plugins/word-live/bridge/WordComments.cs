using System.Runtime.InteropServices;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    internal static bool RunCommentSelfTest()
    {
        ValidateCommentGuard(12, "Treść", 2, 12, "Treść", 2);
        try
        {
            ValidateCommentGuard(13, "Treść", 2, 12, "Treść", 2);
            return false;
        }
        catch (InvalidOperationException)
        {
            return true;
        }
    }

    private static object ListComments(dynamic document, JsonElement args)
    {
        var includeReplies = GetOptionalBoolean(args, "includeReplies", true);
        var contextCharacters = GetOptionalInteger(args, "contextCharacters", 45, 0, 250);
        var maxComments = GetOptionalInteger(args, "maxComments", 200, 1, 2_000);
        object? commentsObject = null;
        var results = new List<object>();
        try
        {
            document.Repaginate();
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            var count = (int)comments.Count;
            var visibleCount = Math.Min(count, maxComments);
            for (var index = 1; index <= visibleCount; index++)
            {
                object? commentObject = null;
                object? repliesObject = null;
                try
                {
                    commentObject = comments.Item(index);
                    repliesObject = ((dynamic)commentObject).Replies;
                    dynamic replies = repliesObject;
                    var replyCount = (int)replies.Count;
                    var replyResults = new List<object>();
                    if (includeReplies)
                    {
                        for (var replyIndex = 1; replyIndex <= replyCount; replyIndex++)
                        {
                            object? replyObject = null;
                            try
                            {
                                replyObject = replies.Item(replyIndex);
                                replyResults.Add(ReadCommentSnapshot(
                                    (object)document,
                                    replyObject,
                                    index,
                                    replyIndex,
                                    totalPages,
                                    contextCharacters,
                                    replyCount: 0));
                            }
                            finally { ReleaseCom(replyObject); }
                        }
                    }
                    results.Add(ReadCommentSnapshot(
                        (object)document,
                        commentObject,
                        index,
                        reply: null,
                        totalPages,
                        contextCharacters,
                        replyCount,
                        includeReplies ? replyResults : null));
                }
                finally
                {
                    ReleaseCom(repliesObject);
                    ReleaseCom(commentObject);
                }
            }

            return new
            {
                document = (string)document.Name,
                count,
                returned = results.Count,
                truncated = count > maxComments,
                includeReplies,
                comments = results,
            };
        }
        finally { ReleaseCom(commentsObject); }
    }

    private static object GetComment(dynamic document, JsonElement args)
    {
        var commentIndex = GetRequiredInteger(args, "comment", 1, int.MaxValue);
        var replyIndex = GetOptionalNullableInteger(args, "reply", 1, int.MaxValue);
        var contextCharacters = GetOptionalInteger(args, "contextCharacters", 90, 0, 500);
        object? commentsObject = null;
        object? commentObject = null;
        object? repliesObject = null;
        object? targetObject = null;
        try
        {
            document.Repaginate();
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            if (commentIndex > (int)comments.Count)
                throw new ArgumentOutOfRangeException("comment", $"Dokument zawiera {(int)comments.Count} komentarzy głównych.");
            commentObject = comments.Item(commentIndex);
            repliesObject = ((dynamic)commentObject).Replies;
            dynamic replies = repliesObject;
            var replyCount = (int)replies.Count;
            targetObject = replyIndex.HasValue
                ? replyIndex.Value <= replyCount
                    ? replies.Item(replyIndex.Value)
                    : throw new ArgumentOutOfRangeException("reply", $"Komentarz {commentIndex} zawiera {replyCount} odpowiedzi.")
                : commentObject;
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            return new
            {
                document = (string)document.Name,
                item = ReadCommentSnapshot(
                    (object)document,
                    targetObject,
                    commentIndex,
                    replyIndex,
                    totalPages,
                    contextCharacters,
                    replyIndex.HasValue ? 0 : replyCount),
            };
        }
        finally
        {
            if (!ReferenceEquals(targetObject, commentObject)) ReleaseCom(targetObject);
            ReleaseCom(repliesObject);
            ReleaseCom(commentObject);
            ReleaseCom(commentsObject);
        }
    }

    private static object InsertComment(dynamic document, JsonElement args)
    {
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        if (string.IsNullOrWhiteSpace(text)) throw new ArgumentException("text nie może być pusty.");
        var shouldSave = GetOptionalBoolean(args, "save", true);
        object? anchorObject = null;
        object? selectionObject = null;
        object? commentsObject = null;
        object? commentObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        var countBefore = 0;
        try
        {
            anchorObject = ResolveCommentAnchor(
                (object)document,
                args,
                out selectionObject,
                out var location,
                out var start,
                out var end,
                out var anchorText);
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            countBefore = (int)comments.Count;
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: dodaj komentarz");
            undoStarted = true;
            commentObject = comments.Add(anchorObject, text);
            changed = true;

            var actualText = ReadCommentBody(commentObject);
            var actualStart = ReadCommentScopeStart(commentObject);
            if (!string.Equals(actualText, NormalizePageText(text), StringComparison.Ordinal) || actualStart != start || (int)comments.Count != countBefore + 1)
                throw new InvalidOperationException("Kontrola końcowa nie potwierdziła utworzenia komentarza przy zamówionym zakresie.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            document.Repaginate();
            var totalPages = GetDocumentPageCount((object)document, includeFootnotes: true);
            return new
            {
                document = (string)document.Name,
                action = "insert_comment",
                saved = (bool)document.Saved,
                details = new
                {
                    comment = Convert.ToInt32(((dynamic)commentObject).Index),
                    location,
                    scopeStart = start,
                    scopeEnd = end,
                    scopeText = anchorText,
                    page = FindPageForPosition((object)document, start, totalPages),
                    text = actualText,
                    author = ReadCommentAuthor(commentObject),
                    verified = true,
                    nativeComment = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            if (!RollBackCommentEdit(document, undoRecordObject, ref undoStarted, changed))
                throw new InvalidOperationException("Nie udało się dodać komentarza ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie dodać komentarza. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            ReleaseCom(commentObject);
            ReleaseCom(commentsObject);
            ReleaseCom(anchorObject);
            ReleaseCom(selectionObject);
        }
    }

    private static object AddCommentReply(dynamic document, JsonElement args)
    {
        var commentIndex = GetRequiredInteger(args, "comment", 1, int.MaxValue);
        var text = NormalizeForWord(GetRequiredString(args, "text"));
        if (string.IsNullOrWhiteSpace(text)) throw new ArgumentException("text nie może być pusty.");
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var expectedText = GetOptionalNullableString(args, "expectedText");
        var expectedReplyCount = GetOptionalNullableInteger(args, "expectedReplyCount", 0, int.MaxValue);
        var shouldSave = GetOptionalBoolean(args, "save", true);
        object? commentsObject = null;
        object? commentObject = null;
        object? commentRangeObject = null;
        object? repliesObject = null;
        object? replyObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            if (commentIndex > (int)comments.Count)
                throw new ArgumentOutOfRangeException("comment", $"Dokument zawiera {(int)comments.Count} komentarzy głównych.");
            commentObject = comments.Item(commentIndex);
            repliesObject = ((dynamic)commentObject).Replies;
            dynamic replies = repliesObject;
            var countBefore = (int)replies.Count;
            ValidateCommentGuard(
                ReadCommentScopeStart(commentObject),
                ReadCommentBody(commentObject),
                countBefore,
                expectedStart,
                expectedText,
                expectedReplyCount);

            commentRangeObject = ((dynamic)commentObject).Range;
            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: odpowiedź na komentarz");
            undoStarted = true;
            replyObject = replies.Add(commentRangeObject, text);
            changed = true;
            var actualText = ReadCommentBody(replyObject);
            if ((int)replies.Count != countBefore + 1 || !string.Equals(actualText, NormalizePageText(text), StringComparison.Ordinal))
                throw new InvalidOperationException("Kontrola końcowa nie potwierdziła dodania odpowiedzi.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "add_comment_reply",
                saved = (bool)document.Saved,
                details = new
                {
                    comment = commentIndex,
                    reply = (int)replies.Count,
                    text = actualText,
                    author = ReadCommentAuthor(replyObject),
                    verified = true,
                    nativeReply = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            if (!RollBackCommentEdit(document, undoRecordObject, ref undoStarted, changed))
                throw new InvalidOperationException("Nie udało się dodać odpowiedzi ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie dodać odpowiedzi. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            ReleaseCom(replyObject);
            ReleaseCom(repliesObject);
            ReleaseCom(commentRangeObject);
            ReleaseCom(commentObject);
            ReleaseCom(commentsObject);
        }
    }

    private static object UpdateComment(dynamic document, JsonElement args)
    {
        var commentIndex = GetRequiredInteger(args, "comment", 1, int.MaxValue);
        var replyIndex = GetOptionalNullableInteger(args, "reply", 1, int.MaxValue);
        var newText = GetOptionalNullableString(args, "text");
        if (newText is not null)
        {
            newText = NormalizeForWord(newText);
            if (string.IsNullOrWhiteSpace(newText)) throw new ArgumentException("text nie może być pusty.");
        }
        var done = GetOptionalNullableBoolean(args, "done");
        if (newText is null && !done.HasValue) throw new ArgumentException("Podaj text lub done.");
        if (replyIndex.HasValue && done.HasValue)
            throw new ArgumentException("Stan done można zmienić tylko dla głównego komentarza, nie pojedynczej odpowiedzi.");
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var expectedText = GetOptionalNullableString(args, "expectedText");
        var shouldSave = GetOptionalBoolean(args, "save", true);
        object? commentsObject = null;
        object? commentObject = null;
        object? repliesObject = null;
        object? targetObject = null;
        object? rangeObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            if (commentIndex > (int)comments.Count)
                throw new ArgumentOutOfRangeException("comment", $"Dokument zawiera {(int)comments.Count} komentarzy głównych.");
            commentObject = comments.Item(commentIndex);
            repliesObject = ((dynamic)commentObject).Replies;
            dynamic replies = repliesObject;
            var replyCount = (int)replies.Count;
            targetObject = replyIndex.HasValue
                ? replyIndex.Value <= replyCount
                    ? replies.Item(replyIndex.Value)
                    : throw new ArgumentOutOfRangeException("reply", $"Komentarz {commentIndex} zawiera {replyCount} odpowiedzi.")
                : commentObject;
            var originalText = ReadCommentBody(targetObject);
            var originalDone = ReadCommentDone(targetObject);
            ValidateCommentGuard(ReadCommentScopeStart(targetObject), originalText, replyCount, expectedStart, expectedText, null);

            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: zmień komentarz");
            undoStarted = true;
            if (newText is not null)
            {
                rangeObject = ((dynamic)targetObject).Range;
                ((dynamic)rangeObject).Text = newText;
                changed = true;
            }
            if (done.HasValue)
            {
                ((dynamic)targetObject).Done = done.Value;
                changed = true;
            }
            var actualText = ReadCommentBody(targetObject);
            var actualDone = ReadCommentDone(targetObject);
            if ((newText is not null && !string.Equals(actualText, NormalizePageText(newText), StringComparison.Ordinal)) ||
                (done.HasValue && actualDone != done.Value))
                throw new InvalidOperationException("Kontrola końcowa nie potwierdziła zmiany komentarza.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "update_comment",
                saved = (bool)document.Saved,
                details = new
                {
                    comment = commentIndex,
                    reply = replyIndex,
                    text = actualText,
                    done = actualDone,
                    textChanged = newText is not null && !string.Equals(originalText, actualText, StringComparison.Ordinal),
                    statusChanged = done.HasValue && originalDone != actualDone,
                    verified = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            if (!RollBackCommentEdit(document, undoRecordObject, ref undoStarted, changed))
                throw new InvalidOperationException("Nie udało się zmienić komentarza ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie zmienić komentarza. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(rangeObject);
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            if (!ReferenceEquals(targetObject, commentObject)) ReleaseCom(targetObject);
            ReleaseCom(repliesObject);
            ReleaseCom(commentObject);
            ReleaseCom(commentsObject);
        }
    }

    private static object DeleteComment(dynamic document, JsonElement args)
    {
        var commentIndex = GetRequiredInteger(args, "comment", 1, int.MaxValue);
        var replyIndex = GetOptionalNullableInteger(args, "reply", 1, int.MaxValue);
        var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
        var expectedText = GetOptionalNullableString(args, "expectedText");
        var shouldSave = GetOptionalBoolean(args, "save", true);
        object? commentsObject = null;
        object? commentObject = null;
        object? repliesObject = null;
        object? targetObject = null;
        object? applicationObject = null;
        object? undoRecordObject = null;
        var undoStarted = false;
        var changed = false;
        try
        {
            commentsObject = document.Comments;
            dynamic comments = commentsObject;
            var commentsBefore = (int)comments.Count;
            if (commentIndex > commentsBefore)
                throw new ArgumentOutOfRangeException("comment", $"Dokument zawiera {commentsBefore} komentarzy głównych.");
            commentObject = comments.Item(commentIndex);
            repliesObject = ((dynamic)commentObject).Replies;
            dynamic replies = repliesObject;
            var repliesBefore = (int)replies.Count;
            targetObject = replyIndex.HasValue
                ? replyIndex.Value <= repliesBefore
                    ? replies.Item(replyIndex.Value)
                    : throw new ArgumentOutOfRangeException("reply", $"Komentarz {commentIndex} zawiera {repliesBefore} odpowiedzi.")
                : commentObject;
            var deletedText = ReadCommentBody(targetObject);
            ValidateCommentGuard(ReadCommentScopeStart(targetObject), deletedText, repliesBefore, expectedStart, expectedText, null);

            applicationObject = document.Application;
            undoRecordObject = ((dynamic)applicationObject).UndoRecord;
            ((dynamic)undoRecordObject).StartCustomRecord("Word Live: usuń komentarz");
            undoStarted = true;
            ((dynamic)targetObject).DeleteRecursively();
            changed = true;
            var verified = replyIndex.HasValue
                ? (int)replies.Count == repliesBefore - 1
                : (int)comments.Count == commentsBefore - 1;
            if (!verified) throw new InvalidOperationException("Kontrola końcowa nie potwierdziła usunięcia komentarza.");

            ((dynamic)undoRecordObject).EndCustomRecord();
            undoStarted = false;
            if (shouldSave) document.Save();
            return new
            {
                document = (string)document.Name,
                action = "delete_comment",
                saved = (bool)document.Saved,
                details = new
                {
                    comment = commentIndex,
                    reply = replyIndex,
                    deletedText,
                    deletedReplies = replyIndex.HasValue ? 0 : repliesBefore,
                    deletedThread = !replyIndex.HasValue,
                    verified = true,
                    atomicUndoRecord = true,
                },
            };
        }
        catch (Exception error)
        {
            if (!RollBackCommentEdit(document, undoRecordObject, ref undoStarted, changed))
                throw new InvalidOperationException("Nie udało się usunąć komentarza ani potwierdzić automatycznego wycofania. Dokumentu nie zapisano.", error);
            throw new InvalidOperationException("Nie udało się bezpiecznie usunąć komentarza. Operacja została wycofana.", error);
        }
        finally
        {
            ReleaseCom(undoRecordObject);
            ReleaseCom(applicationObject);
            if (!ReferenceEquals(targetObject, commentObject)) ReleaseCom(targetObject);
            ReleaseCom(repliesObject);
            ReleaseCom(commentObject);
            ReleaseCom(commentsObject);
        }
    }

    private static object ResolveCommentAnchor(
        object documentObject,
        JsonElement args,
        out object? selectionObject,
        out string location,
        out int start,
        out int end,
        out string anchorText)
    {
        dynamic document = documentObject;
        selectionObject = null;
        location = GetOptionalString(args, "location", "selection").Trim().ToLowerInvariant();
        object? contentObject = null;
        object? paragraphsObject = null;
        object? paragraphObject = null;
        object? paragraphRangeObject = null;
        try
        {
            contentObject = document.Content;
            dynamic content = contentObject;
            var contentEnd = Math.Max(0, (int)content.End - 1);
            object rangeObject;
            switch (location)
            {
                case "selection":
                    selectionObject = GetDocumentSelection(document);
                    rangeObject = (object)((dynamic)selectionObject).Range;
                    break;
                case "text":
                    var find = NormalizeForWord(GetRequiredString(args, "anchorText"));
                    if (find.Length == 0) throw new ArgumentException("anchorText nie może być pusty.");
                    var occurrence = GetOptionalInteger(args, "occurrence", 1, 1, 10_000);
                    var matchCase = GetOptionalBoolean(args, "matchCase", true);
                    var wholeWord = GetOptionalBoolean(args, "wholeWord", false);
                    var expectedStart = GetOptionalNullableInteger(args, "expectedStart", 0, int.MaxValue);
                    var expectedCount = GetOptionalNullableInteger(args, "expectedCount", 0, 10_000);
                    var matches = FindNativeTextMatches((object)document, find, matchCase, wholeWord, 10_001, 45);
                    if (matches.Count > 10_000) throw new InvalidOperationException("Znaleziono ponad 10 000 trafień. Zawęź tekst kotwicy.");
                    if (expectedCount.HasValue && matches.Count != expectedCount.Value)
                        throw new InvalidOperationException($"Liczba trafień zmieniła się: oczekiwano {expectedCount.Value}, jest {matches.Count}.");
                    if (occurrence > matches.Count)
                        throw new ArgumentOutOfRangeException("occurrence", $"Znaleziono tylko {matches.Count} trafień tekstu kotwicy.");
                    var match = matches[occurrence - 1];
                    if (expectedStart.HasValue && match.Start != expectedStart.Value)
                        throw new InvalidOperationException($"Pozycja kotwicy zmieniła się: oczekiwano {expectedStart.Value}, jest {match.Start}.");
                    if (match.Protected)
                        throw new InvalidOperationException("Tekst kotwicy znajduje się w chronionym obszarze Worda.");
                    return FinalizeCommentAnchor(document, match.Start, match.End, out start, out end, out anchorText);
                case "range":
                    start = GetOptionalNullableInteger(args, "start", 0, contentEnd) ??
                            throw new ArgumentException("Dla location=range podaj start.");
                    end = GetOptionalNullableInteger(args, "end", 0, contentEnd) ??
                          throw new ArgumentException("Dla location=range podaj end.");
                    if (end < start) throw new ArgumentException("end nie może być mniejsze niż start.");
                    return FinalizeCommentAnchor(document, start, end, out start, out end, out anchorText);
                case "paragraph":
                    paragraphsObject = document.Paragraphs;
                    dynamic paragraphs = paragraphsObject;
                    var paragraphIndex = GetOptionalNullableInteger(args, "paragraph", 1, (int)paragraphs.Count) ??
                                         throw new ArgumentException("Dla location=paragraph podaj paragraph.");
                    paragraphObject = paragraphs.Item(paragraphIndex);
                    paragraphRangeObject = ((dynamic)paragraphObject).Range;
                    start = (int)((dynamic)paragraphRangeObject).Start;
                    end = Math.Max(start, Math.Min(contentEnd, (int)((dynamic)paragraphRangeObject).End - 1));
                    return FinalizeCommentAnchor(document, start, end, out start, out end, out anchorText);
                case "position":
                    start = GetOptionalNullableInteger(args, "characterPosition", 0, contentEnd) ??
                            throw new ArgumentException("Dla location=position podaj characterPosition.");
                    return FinalizeCommentAnchor(document, start, start, out start, out end, out anchorText);
                default:
                    throw new ArgumentException("location musi mieć wartość selection, text, range, paragraph albo position.");
            }

            dynamic range = rangeObject;
            start = (int)range.Start;
            end = (int)range.End;
            anchorText = NormalizePageText(Convert.ToString(range.Text) ?? string.Empty).TrimEnd();
            return rangeObject;
        }
        finally
        {
            ReleaseCom(paragraphRangeObject);
            ReleaseCom(paragraphObject);
            ReleaseCom(paragraphsObject);
            ReleaseCom(contentObject);
        }
    }

    private static object FinalizeCommentAnchor(dynamic document, int requestedStart, int requestedEnd, out int start, out int end, out string text)
    {
        object rangeObject = document.Range(requestedStart, requestedEnd);
        dynamic range = rangeObject;
        start = (int)range.Start;
        end = (int)range.End;
        text = NormalizePageText(Convert.ToString(range.Text) ?? string.Empty).TrimEnd();
        return rangeObject;
    }

    private static object ReadCommentSnapshot(
        object documentObject,
        object commentObject,
        int comment,
        int? reply,
        int totalPages,
        int contextCharacters,
        int replyCount,
        IReadOnlyList<object>? replies = null)
    {
        dynamic document = documentObject;
        object? scopeObject = null;
        object? contextObject = null;
        object? contentObject = null;
        try
        {
            scopeObject = ((dynamic)commentObject).Scope;
            dynamic scope = scopeObject;
            var start = (int)scope.Start;
            var end = (int)scope.End;
            contentObject = document.Content;
            var contentEnd = Math.Max(0, (int)((dynamic)contentObject).End - 1);
            var contextStart = Math.Max(0, start - contextCharacters);
            var contextEnd = Math.Min(contentEnd, end + contextCharacters);
            contextObject = document.Range(contextStart, contextEnd);
            return new
            {
                comment,
                reply,
                text = ReadCommentBody(commentObject),
                author = ReadCommentAuthor(commentObject),
                initials = ReadOptionalCommentString(commentObject, "Initial"),
                date = ReadCommentDate(commentObject),
                done = ReadCommentDone(commentObject),
                scopeStart = start,
                scopeEnd = end,
                scopeText = NormalizePageText(Convert.ToString(scope.Text) ?? string.Empty).TrimEnd(),
                page = FindPageForPosition(documentObject, start, totalPages),
                context = NormalizePageText(Convert.ToString(((dynamic)contextObject).Text) ?? string.Empty).Trim(),
                replyCount,
                replies,
            };
        }
        finally
        {
            ReleaseCom(contentObject);
            ReleaseCom(contextObject);
            ReleaseCom(scopeObject);
        }
    }

    private static string ReadCommentBody(object commentObject)
    {
        object? rangeObject = null;
        try
        {
            rangeObject = ((dynamic)commentObject).Range;
            return NormalizePageText(Convert.ToString(((dynamic)rangeObject).Text) ?? string.Empty).TrimEnd();
        }
        finally { ReleaseCom(rangeObject); }
    }

    private static int ReadCommentScopeStart(object commentObject)
    {
        object? scopeObject = null;
        try
        {
            scopeObject = ((dynamic)commentObject).Scope;
            return (int)((dynamic)scopeObject).Start;
        }
        finally { ReleaseCom(scopeObject); }
    }

    private static string? ReadCommentAuthor(object commentObject)
    {
        var author = ReadOptionalCommentString(commentObject, "Author");
        if (!string.IsNullOrWhiteSpace(author)) return author;
        object? contactObject = null;
        try
        {
            contactObject = ((dynamic)commentObject).Contact;
            return Convert.ToString(((dynamic)contactObject).Name);
        }
        catch { return null; }
        finally { ReleaseCom(contactObject); }
    }

    private static string? ReadOptionalCommentString(object commentObject, string property)
    {
        try
        {
            return property switch
            {
                "Author" => Convert.ToString(((dynamic)commentObject).Author),
                "Initial" => Convert.ToString(((dynamic)commentObject).Initial),
                _ => null,
            };
        }
        catch { return null; }
    }

    private static DateTime? ReadCommentDate(object commentObject)
    {
        try { return Convert.ToDateTime(((dynamic)commentObject).Date); }
        catch { return null; }
    }

    private static bool? ReadCommentDone(object commentObject)
    {
        try { return Convert.ToBoolean(((dynamic)commentObject).Done); }
        catch { return null; }
    }

    private static void ValidateCommentGuard(
        int actualStart,
        string actualText,
        int actualReplyCount,
        int? expectedStart,
        string? expectedText,
        int? expectedReplyCount)
    {
        if (expectedStart.HasValue && actualStart != expectedStart.Value)
            throw new InvalidOperationException($"Zakres komentarza przesunął się: oczekiwano {expectedStart.Value}, jest {actualStart}.");
        if (expectedText is not null && !string.Equals(actualText, NormalizePageText(expectedText).TrimEnd(), StringComparison.Ordinal))
            throw new InvalidOperationException("Treść komentarza zmieniła się od ostatniego odczytu.");
        if (expectedReplyCount.HasValue && actualReplyCount != expectedReplyCount.Value)
            throw new InvalidOperationException($"Liczba odpowiedzi zmieniła się: oczekiwano {expectedReplyCount.Value}, jest {actualReplyCount}.");
    }

    private static bool RollBackCommentEdit(dynamic document, object? undoRecordObject, ref bool undoStarted, bool changed)
    {
        if (undoStarted)
        {
            try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
            undoStarted = false;
        }
        if (!changed) return true;
        try
        {
            return Convert.ToBoolean(document.Undo(1));
        }
        catch { return false; }
    }
}
