using System.Text.Json;

namespace WordLiveBridge;

internal sealed partial class WordController
{
    private static bool RunObjectPagingSelfTest()
    {
        var first = new ObjectPage(0, 2);
        var last = new ObjectPage(2, 2);
        var beyond = new ObjectPage(int.MaxValue, 2);
        return first.Indexes(3).SequenceEqual(new[] { 1, 2 }) && first.NextOffset(3) == 2
            && last.Indexes(3).SequenceEqual(new[] { 3 }) && last.NextOffset(3) is null
            && !beyond.Indexes(3).Any() && !beyond.HasMore(3) && beyond.NextOffset(3) is null
            && !first.Indexes(0).Any() && first.NextOffset(0) is null;
    }
    private sealed record ObjectPage(int Offset, int Limit)
    {
        internal int Skipped(int total) => Math.Min(Offset, total);
        internal int Returned(int total) => Math.Min(Limit, total - Skipped(total));
        internal bool HasMore(int total) => total - Skipped(total) > Limit;
        internal int? NextOffset(int total) => HasMore(total) ? Offset + Returned(total) : null;
        internal IEnumerable<int> Indexes(int total) =>
            Enumerable.Range(Skipped(total), Returned(total)).Select(index => index + 1);
    }
    private static ObjectPage ReadObjectPage(JsonElement args) => new(
        GetOptionalInteger(args, "offset", 0, 0, int.MaxValue),
        GetOptionalNullableInteger(args, "maxItems", 1, 2000) ?? int.MaxValue);
}
