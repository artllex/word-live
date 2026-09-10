using System.Text.Json;

namespace WordLiveBridge;

internal static class Program
{
    private const string MutexName = @"Local\WordLiveBridge-5B64FA8D-127F-47B7-9B56-90889EAE37D8";
    private const string StopEventName = MutexName + "-Stop";

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Contains("--self-test", StringComparer.OrdinalIgnoreCase))
        {
            return RunSelfTest();
        }

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        var stopOnly = args.Contains("--stop", StringComparer.OrdinalIgnoreCase);
        var ensureStarted = args.Contains("--ensure-started", StringComparer.OrdinalIgnoreCase);
        var quiet = args.Contains("--quiet", StringComparer.OrdinalIgnoreCase);
        try
        {
            using var startup = new Mutex(false, MutexName + "-Startup");
            if (!Acquire(startup, TimeSpan.FromSeconds(quiet ? 5 : 50)))
                throw new InvalidOperationException("Inne uruchomienie mostu nadal trwa. Spróbuj ponownie później.");
            using var mutex = new Mutex(false, MutexName);
            var ownsInstance = false;
            var ownsStartup = true;
            try
            {
                ownsInstance = Acquire(mutex, TimeSpan.Zero);
                if (!ownsInstance)
                {
                    if (ensureStarted) return 0;
                    if (!EventWaitHandle.TryOpenExisting(StopEventName, out var previousStop))
                        throw new InvalidOperationException("Starsza wersja mostu nie obsługuje łagodnego restartu. Zakończ ją z zasobnika systemowego i uruchom most ponownie.");
                    using (previousStop) previousStop.Set();
                    ownsInstance = Acquire(mutex, TimeSpan.FromSeconds(45));
                    if (!ownsInstance)
                        throw new InvalidOperationException("Poprzedni most nie zakończył pracy w ciągu 45 sekund. Nie przerwano jego operacji Worda. Spróbuj ponownie później.");
                }
                if (stopOnly) return 0;
                using var stop = new EventWaitHandle(false, EventResetMode.ManualReset, StopEventName);
                stop.Reset();
                using var context = new BridgeApplicationContext(stop);
                startup.ReleaseMutex();
                ownsStartup = false;
                Application.Run(context);
            }
            finally
            {
                if (ownsInstance) mutex.ReleaseMutex();
                if (ownsStartup) startup.ReleaseMutex();
            }
            return 0;
        }
        catch (Exception error)
        {
            if (quiet)
            {
                Console.Error.WriteLine(error.Message);
                return 1;
            }
            MessageBox.Show(
                $"Nie udało się uruchomić Word Live Bridge.\n\n{error.Message}",
                "Word Live Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return 1;
        }
    }

    private static bool Acquire(Mutex mutex, TimeSpan timeout)
    {
        try { return mutex.WaitOne(timeout); }
        catch (AbandonedMutexException) { return true; }
    }

    private static int RunSelfTest()
    {
        try
        {
            var sample = "def greet(name: str) -> str:\r    # komentarz\r    return f\"Cześć, {name}!\"\r";
            var spans = PythonSyntax.Analyze(sample);
            var hasRequiredKinds = new[] { "keyword", "declaration", "comment", "string", "builtin" }
                .All(kind => spans.Any(span => span.Kind == kind));
            var documents = new[]
            {
                new OpenDocumentInfo("test.docx", @"C:\Dokumenty\test.docx"),
                new OpenDocumentInfo("Flashcards.docx", @"C:\Dokumenty\Flashcards.docx"),
            };
            var documentSelectionWorks =
                DocumentSelector.ResolveIndex(documents, "test") == 0 &&
                DocumentSelector.ResolveIndex(documents, "Flashcards.docx") == 1 &&
                DocumentSelector.ResolveIndex(documents, @"C:\Dokumenty\Flashcards.docx") == 1;
            var tableSupportWorks = WordController.RunTableSelfTest();
            var formattingSupportWorks = WordController.RunFormattingSelfTest();
            var structureSupportWorks = WordController.RunStructureSelfTest();
            var typographySupportWorks = WordController.RunTypographySelfTest();
            var equationSupportWorks = WordController.RunEquationSelfTest();
            var safeTextReplacementWorks = WordController.RunTextReplacementSelfTest();
            var visualSupportWorks = WordController.RunVisualSelfTest();
            var captionSupportWorks = WordController.RunCaptionSelfTest();
            var commentSupportWorks = WordController.RunCommentSelfTest();
            var languageReviewSupportWorks = WordController.RunLanguageReviewSelfTest();
            var safeComExecution = ComExecution.RunSelfTest();
            var editTransactions = WordController.RunEditTransactionSelfTest();
            var performanceTimings = WordPerformance.RunSelfTest();
            var boundedQueue = BridgeServer.RunSelfTestAsync().GetAwaiter().GetResult();
            var ok = safeComExecution && editTransactions && performanceTimings && boundedQueue && hasRequiredKinds && documentSelectionWorks && tableSupportWorks && formattingSupportWorks &&
                     structureSupportWorks && typographySupportWorks && equationSupportWorks && safeTextReplacementWorks &&
                     visualSupportWorks && captionSupportWorks && commentSupportWorks && languageReviewSupportWorks;
            var payload = JsonSerializer.Serialize(new
            {
                ok,
                safeComExecution,
                editTransactions,
                performanceTimings,
                boundedQueue,
                syntaxSpans = spans.Count,
                documentSelection = documentSelectionWorks,
                tableSupport = tableSupportWorks,
                formattingSupport = formattingSupportWorks,
                structureSupport = structureSupportWorks,
                typographySupport = typographySupportWorks,
                equationSupport = equationSupportWorks,
                safeTextReplacement = safeTextReplacementWorks,
                visualSupport = visualSupportWorks,
                captionSupport = captionSupportWorks,
                commentSupport = commentSupportWorks,
                languageReviewSupport = languageReviewSupportWorks,
                tokenPath = TokenStore.TokenPath,
            });
            Console.WriteLine(payload);
            return ok ? 0 : 2;
        }
        catch
        {
            return 3;
        }
    }
}

internal sealed class BridgeApplicationContext : ApplicationContext
{
    private readonly SynchronizationContext _uiContext;
    private readonly System.Windows.Forms.Timer _stopTimer;
    private readonly EventWaitHandle _stop;
    private readonly WordController _wordController;
    private readonly BridgeServer _server;
    private bool _disposed;

    public BridgeApplicationContext(EventWaitHandle stop)
    {
        _uiContext = new WindowsFormsSynchronizationContext();
        SynchronizationContext.SetSynchronizationContext(_uiContext);
        _wordController = new WordController();

        _stop = stop;
        _server = new BridgeServer(ExecuteOnWordThreadAsync);
        _server.Start();
        _stopTimer = new System.Windows.Forms.Timer { Interval = 200 };
        _stopTimer.Tick += (_, _) =>
        {
            // Runs on the Word STA thread, only after the current operation returns.
            if (_stop.WaitOne(0) && _server.PendingCommands == 0) ExitThread();
        };
        _stopTimer.Start();
    }

    private Task<object> ExecuteOnWordThreadAsync(BridgeCommand command)
    {
        var queued = System.Diagnostics.Stopwatch.StartNew();
        var completion = new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
        _uiContext.Post(_ =>
        {
            try
            {
                if (_stop.WaitOne(0))
                    throw new InvalidOperationException("Most jest ponownie uruchamiany. Ponów polecenie za chwilę.");
                if (queued.Elapsed > TimeSpan.FromSeconds(20))
                    throw new InvalidOperationException("Przekroczono czas oczekiwania w kolejce. Polecenie nie zostało wykonane.");
                command.Timings.QueueMs = queued.Elapsed.TotalMilliseconds;
                completion.SetResult(WordPerformance.Measure(command.Timings, () => _wordController.Execute(command)));
            }
            catch (Exception error)
            {
                completion.SetException(error);
            }
        }, null);
        return completion.Task;
    }

    protected override void ExitThreadCore()
    {
        Dispose();
        base.ExitThreadCore();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && !_disposed)
        {
            _disposed = true;
            _server.Dispose();
            _stopTimer.Stop();
            _stopTimer.Dispose();
        }
        base.Dispose(disposing);
    }
}

internal static class JsonDefaults
{
    internal static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web)
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = false,
    };
}
