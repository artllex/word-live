using System.Diagnostics;

namespace WordLiveBridge;

internal sealed class CommandTimings
{
    public double QueueMs { get; set; }
    public double WordMs { get; set; }
    public int RepaginationCount { get; set; }
    public double RepaginationMs { get; set; }
}

internal static class WordPerformance
{
    [ThreadStatic] private static CommandTimings? _current;

    internal static bool RunSelfTest()
    {
        var timings = new CommandTimings();
        var probe = new PageProbe();
        Measure(timings, () => { Repaginate(probe); Repaginate(probe); return true; });
        Repaginate(probe);
        return probe.Calls == 3 && timings.RepaginationCount == 2 && timings.WordMs >= timings.RepaginationMs;
    }

    private sealed class PageProbe
    {
        public int Calls;
        public void Repaginate() { Calls++; }
    }

    internal static T Measure<T>(CommandTimings timings, Func<T> operation)
    {
        var previous = _current;
        _current = timings;
        var clock = Stopwatch.StartNew();
        try { return operation(); }
        finally { timings.WordMs = clock.Elapsed.TotalMilliseconds; _current = previous; }
    }

    internal static void Repaginate(dynamic document)
    {
        var clock = Stopwatch.StartNew();
        try { document.Repaginate(); }
        finally {
            if (_current is not null) {
                _current.RepaginationCount++;
                _current.RepaginationMs += clock.Elapsed.TotalMilliseconds;
            }
        }
    }
}
