using System.Text.Json;

namespace WordLiveBridge;

internal static class Program
{
    private const string MutexName = @"Local\WordLiveBridge-5B64FA8D-127F-47B7-9B56-90889EAE37D8";

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Contains("--self-test", StringComparer.OrdinalIgnoreCase))
        {
            return RunSelfTest();
        }

        using var mutex = new Mutex(initiallyOwned: true, MutexName, out var isFirstInstance);
        if (!isFirstInstance)
        {
            MessageBox.Show(
                "Word Live Bridge jest już uruchomiony.",
                "Word Live Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return 0;
        }

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            using var context = new BridgeApplicationContext();
            Application.Run(context);
            return 0;
        }
        catch (Exception error)
        {
            MessageBox.Show(
                $"Nie udało się uruchomić Word Live Bridge.\n\n{error.Message}",
                "Word Live Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return 1;
        }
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
            var ok = hasRequiredKinds && documentSelectionWorks && tableSupportWorks && formattingSupportWorks && structureSupportWorks && typographySupportWorks;
            var payload = JsonSerializer.Serialize(new
            {
                ok,
                syntaxSpans = spans.Count,
                documentSelection = documentSelectionWorks,
                tableSupport = tableSupportWorks,
                formattingSupport = formattingSupportWorks,
                structureSupport = structureSupportWorks,
                typographySupport = typographySupportWorks,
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
    private readonly NotifyIcon _notifyIcon;
    private readonly WordController _wordController;
    private readonly BridgeServer _server;
    private bool _disposed;

    public BridgeApplicationContext()
    {
        _uiContext = new WindowsFormsSynchronizationContext();
        SynchronizationContext.SetSynchronizationContext(_uiContext);
        _wordController = new WordController();

        var menu = new ContextMenuStrip();
        menu.Items.Add("Stan połączenia", null, ShowStatus);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Zakończ", null, ExitBridge);

        _notifyIcon = new NotifyIcon
        {
            Icon = SystemIcons.Application,
            Text = "Word Live Bridge — aktywny",
            ContextMenuStrip = menu,
            Visible = true,
        };
        _notifyIcon.DoubleClick += ShowStatus;

        _server = new BridgeServer(ExecuteOnWordThreadAsync);
        _server.Start();
    }

    private Task<object> ExecuteOnWordThreadAsync(BridgeCommand command)
    {
        var completion = new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
        _uiContext.Post(_ =>
        {
            try
            {
                completion.SetResult(_wordController.Execute(command));
            }
            catch (Exception error)
            {
                completion.SetException(error);
            }
        }, null);
        return completion.Task;
    }

    private void ShowStatus(object? sender, EventArgs e)
    {
        try
        {
            var result = _wordController.Execute(new BridgeCommand("status", default));
            var json = JsonSerializer.Serialize(result, JsonDefaults.Options);
            using var document = JsonDocument.Parse(json);
            var root = document.RootElement;
            var name = root.TryGetProperty("document", out var value) ? value.GetString() : "(brak)";
            var path = root.TryGetProperty("path", out value) ? value.GetString() : string.Empty;
            MessageBox.Show(
                $"Most działa.\n\nAktywny dokument: {name}\n{path}",
                "Word Live Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception error)
        {
            MessageBox.Show(
                $"Most działa, ale nie można połączyć się z aktywnym dokumentem Worda.\n\n{error.Message}",
                "Word Live Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private void ExitBridge(object? sender, EventArgs e)
    {
        ExitThread();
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
            _notifyIcon.Visible = false;
            _notifyIcon.Dispose();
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
