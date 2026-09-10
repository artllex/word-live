using System.Runtime.InteropServices;

namespace WordLiveBridge;

internal static class ComExecution
{
    // Only connection acquisition may be replayed. Never wrap document edits
    // in a retry loop: Word may already have accepted part of the mutation.
    internal static T Connect<T>(Func<T> acquire, Action<int>? wait = null)
    {
        for (var attempt = 0; ; attempt++)
        {
            try { return acquire(); }
            catch (COMException error) when (attempt < 5 && IsBusy(error))
            {
                (wait ?? Thread.Sleep)(120 * (attempt + 1));
            }
        }
    }

    internal static T ExecuteOnce<T>(string action, Func<T> execute)
    {
        try { return execute(); }
        catch (COMException error)
        {
            throw new InvalidOperationException(
                $"Word odrzucił operację „{action}” (HRESULT 0x{error.HResult:X8}). Nie ponowiono jej automatycznie. Sprawdź stan dokumentu przed kolejną próbą.",
                error);
        }
    }

    private static bool IsBusy(COMException error) =>
        error.HResult == unchecked((int)0x80010001) || error.HResult == unchecked((int)0x8001010A);

    internal static bool RunSelfTest()
    {
        var attempts = 0;
        var writes = 0;
        var busy = unchecked((int)0x80010001);
        try { ExecuteOnce<int>("test", () => { writes++; throw new COMException("busy after write", busy); }); }
        catch (InvalidOperationException) { }
        var result = Connect(() => { if (++attempts < 3) throw new COMException("busy", busy); return 42; }, _ => { });
        var exhausted = 0;
        try { Connect<int>(() => { exhausted++; throw new COMException("busy", busy); }, _ => { }); }
        catch (COMException) { }
        return writes == 1 && attempts == 3 && result == 42 && exhausted == 6;
    }
}
