namespace WordLiveBridge;

internal sealed partial class WordController
{
    internal static bool RunEditTransactionSelfTest()
    {
        var probe = new EditProbe();
        var started = true;
        CommitVerifiedEdit(probe, probe, ref started, true);
        if (started || probe.Events != "end;save;") return false;
        probe.Events = "";
        started = true;
        if (!RollBackVerifiedEdit(probe, probe, ref started, true) || started || probe.Events != "end;undo;") return false;
        probe.Events = "";
        if (!RollBackVerifiedEdit(probe, probe, ref started, false) || probe.Events != "") return false;
        probe.ThrowOnEnd = true;
        started = true;
        try { CommitVerifiedEdit(probe, probe, ref started, true); return false; }
        catch (InvalidOperationException) { return started && probe.Events == ""; }
    }

    private sealed class EditProbe
    {
        public string Events = "";
        public bool ThrowOnEnd;
        public void EndCustomRecord() { if (ThrowOnEnd) throw new InvalidOperationException("test"); Events += "end;"; }
        public void Save() { Events += "save;"; }
        public bool Undo(int count) { Events += "undo;"; return count == 1; }
    }

    // Shared finalization only: each feature retains its own guards and
    // structural verification before invoking this method.
    private static void CommitVerifiedEdit(dynamic document, object undoRecordObject, ref bool undoStarted, bool shouldSave)
    {
        ((dynamic)undoRecordObject).EndCustomRecord();
        undoStarted = false;
        if (shouldSave) document.Save();
    }

    private static bool RollBackVerifiedEdit(dynamic document, object? undoRecordObject, ref bool undoStarted, bool changed)
    {
        if (undoStarted)
        {
            try { ((dynamic)undoRecordObject!).EndCustomRecord(); } catch { }
            undoStarted = false;
        }
        if (!changed) return true;
        try { return Convert.ToBoolean(document.Undo(1)); }
        catch { return false; }
    }
}
