using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed record BridgeCommand(string Action, JsonElement Args)
{
    internal CommandTimings Timings { get; } = new();
}

internal static class TokenStore
{
    internal static string DataDirectory
    {
        get
        {
            var overrideDirectory = Environment.GetEnvironmentVariable("WORD_LIVE_DATA_DIR");
            return string.IsNullOrWhiteSpace(overrideDirectory)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLive")
                : Path.GetFullPath(overrideDirectory);
        }
    }

    internal static string TokenPath => Path.Combine(DataDirectory, "bridge-token.txt");

    internal static string GetOrCreate()
    {
        var directory = Path.GetDirectoryName(TokenPath)!;
        Directory.CreateDirectory(directory);

        if (File.Exists(TokenPath))
        {
            var existing = File.ReadAllText(TokenPath, Encoding.UTF8).Trim();
            if (existing.Length >= 32)
            {
                return existing;
            }
        }

        var bytes = RandomNumberGenerator.GetBytes(32);
        var token = Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        File.WriteAllText(TokenPath, token, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        return token;
    }
}

internal sealed class BridgeServer : IDisposable
{
    internal static int ConfiguredPort
    {
        get
        {
            var configFile = Path.Combine(TokenStore.DataDirectory, "bridge-config.json");
            if (!File.Exists(configFile)) return 8766;
            try
            {
                return ParseConfiguredPort(File.ReadAllText(configFile, Encoding.UTF8));
            }
            catch (Exception error) { throw new InvalidOperationException($"Nieprawidłowa konfiguracja {configFile}: {error.Message}", error); }
        }
    }
    private static int ParseConfiguredPort(string text)
    {
        using var json = JsonDocument.Parse(text);
        if (json.RootElement.ValueKind != JsonValueKind.Object ||
            !json.RootElement.TryGetProperty("port", out var value) || value.ValueKind != JsonValueKind.Number ||
            !value.TryGetDouble(out var port) || port < 1024 || port > 65535 || port != Math.Truncate(port))
            throw new InvalidOperationException("Wymagana liczba całkowita 1024–65535 w polu port.");
        return (int)port;
    }
    private const int MaxRequestBytes = 4 * 1024 * 1024;
    private readonly Func<BridgeCommand, Task<object>> _execute;
    private readonly string _token;
    private readonly TcpListener _listener;
    private readonly int _port;
    private readonly CancellationTokenSource _shutdown = new();
    private readonly SemaphoreSlim _connections = new(16, 16);
    private Task? _acceptLoop;
    private int _pendingCommands;
    internal int PendingCommands => Volatile.Read(ref _pendingCommands);

    internal BridgeServer(Func<BridgeCommand, Task<object>> execute, int? port = null, string? token = null)
    {
        _execute = execute;
        _token = token ?? TokenStore.GetOrCreate();
        _port = port ?? ConfiguredPort;
        _listener = new TcpListener(IPAddress.Loopback, _port);
    }

    internal static async Task<bool> RunSelfTestAsync()
    {
        if (ParseConfiguredPort("{\"port\":18766}") != 18766 || ParseConfiguredPort("{\"port\":18766.0}") != 18766) return false;
        foreach (var invalid in new[] { "{}", "null", "{\"port\":0}", "{\"port\":65536}", "{\"port\":true}", "{\"port\":\"18766\"}", "{\"port\":18766.5}" })
        {
            try { ParseConfiguredPort(invalid); return false; }
            catch (Exception error) when (error is InvalidOperationException || error is JsonException) { }
        }
        var release = new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
        var executed = 0;
        using var server = new BridgeServer(_ => { Interlocked.Increment(ref executed); return release.Task; }, 0, "qa-only-test-token");
        server.Start();
        var port = ((IPEndPoint)server._listener.LocalEndpoint).Port;
        using var http = new System.Net.Http.HttpClient { Timeout = TimeSpan.FromSeconds(8) };
        http.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", "qa-only-test-token");
        async Task<int> Send()
        {
            using var body = new System.Net.Http.StringContent("{\"action\":\"test\",\"args\":{}}", Encoding.UTF8, "application/json");
            using var response = await http.PostAsync($"http://127.0.0.1:{port}/command", body);
            return (int)response.StatusCode;
        }
        var requests = Enumerable.Range(0, 9).Select(_ => Send()).ToArray();
        try {
            var first = await Task.WhenAny(requests);
            if (await first != 503 || Volatile.Read(ref executed) != 8) return false;
            release.SetResult(new { test = true });
            var statuses = await Task.WhenAll(requests);
            return statuses.Count(status => status == 200) == 8 && statuses.Count(status => status == 503) == 1;
        } finally {
            release.TrySetResult(new { test = true });
            try { await Task.WhenAll(requests); } catch { }
        }
    }

    internal void Start()
    {
        try { _listener.Start(); }
        catch (SocketException error) when (error.SocketErrorCode == SocketError.AddressAlreadyInUse)
        {
            throw new InvalidOperationException($"Port {_port} zajmuje inny proces. Word Live Bridge nie został uruchomiony. Ustaw wolny port w {Path.Combine(TokenStore.DataDirectory, "bridge-config.json")}.", error);
        }
        _acceptLoop = Task.Run(AcceptLoopAsync);
    }

    private async Task AcceptLoopAsync()
    {
        while (!_shutdown.IsCancellationRequested)
        {
            try
            {
                var client = await _listener.AcceptTcpClientAsync(_shutdown.Token).ConfigureAwait(false);
                if (!_connections.Wait(0)) { client.Dispose(); continue; }
                _ = HandleAcceptedAsync(client);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (ObjectDisposedException)
            {
                return;
            }
        }
    }

    private async Task HandleAcceptedAsync(TcpClient client)
    {
        try { await HandleClientAsync(client).ConfigureAwait(false); }
        // A disconnected client must not fault a detached task or replay a command.
        catch (IOException) { }
        catch (SocketException) { }
        catch (OperationCanceledException) { }
        catch (ObjectDisposedException) { }
        finally { client.Dispose(); _connections.Release(); }
    }

    private async Task HandleClientAsync(TcpClient client)
    {
        using (client)
        using (var stream = client.GetStream())
        {
            try
            {
                using var readDeadline = CancellationTokenSource.CreateLinkedTokenSource(_shutdown.Token);
                readDeadline.CancelAfter(TimeSpan.FromSeconds(10));
                var request = await ReadRequestAsync(stream, readDeadline.Token).ConfigureAwait(false);
                if (request is null)
                {
                    await WriteJsonAsync(stream, 400, new { ok = false, error = "Nieprawidłowe żądanie HTTP." }).ConfigureAwait(false);
                    return;
                }

                if (request.Method == "GET" && request.Path == "/health")
                {
                    await WriteJsonAsync(stream, 200, new { ok = true, service = "Word Live Bridge", version = "0.1.0" }).ConfigureAwait(false);
                    return;
                }

                if (request.Method != "POST" || request.Path != "/command")
                {
                    await WriteJsonAsync(stream, 404, new { ok = false, error = "Nie znaleziono." }).ConfigureAwait(false);
                    return;
                }

                if (!IsAuthorized(request.Authorization))
                {
                    await WriteJsonAsync(stream, 401, new { ok = false, error = "Brak autoryzacji." }).ConfigureAwait(false);
                    return;
                }

                using var json = JsonDocument.Parse(request.Body);
                var root = json.RootElement;
                if (!root.TryGetProperty("action", out var actionElement) || actionElement.ValueKind != JsonValueKind.String)
                {
                    await WriteJsonAsync(stream, 400, new { ok = false, error = "Brak pola action." }).ConfigureAwait(false);
                    return;
                }

                var action = actionElement.GetString()!;
                var args = root.TryGetProperty("args", out var argsElement) && argsElement.ValueKind == JsonValueKind.Object
                    ? argsElement.Clone()
                    : default;
                if (Interlocked.Increment(ref _pendingCommands) > 8)
                {
                    Interlocked.Decrement(ref _pendingCommands);
                    await WriteJsonAsync(stream, 503, new { ok = false, error = "Kolejka Worda jest pełna. Polecenie nie zostało wykonane." }).ConfigureAwait(false);
                    return;
                }
                try
                {
                    var command = new BridgeCommand(action, args);
                    var result = await _execute(command).ConfigureAwait(false);
                    await WriteJsonAsync(stream, 200, new { ok = true, result, timings = command.Timings }).ConfigureAwait(false);
                }
                finally
                {
                    Interlocked.Decrement(ref _pendingCommands);
                }
            }
            catch (OperationCanceledException) { }
            catch (JsonException)
            {
                await WriteJsonAsync(stream, 400, new { ok = false, error = "Nieprawidłowy JSON." }).ConfigureAwait(false);
            }
            catch (InvalidOperationException error)
            {
                await WriteJsonAsync(stream, 409, new { ok = false, error = error.Message }).ConfigureAwait(false);
            }
            catch (Exception error)
            {
                await WriteJsonAsync(stream, 500, new { ok = false, error = error.Message }).ConfigureAwait(false);
            }
        }
    }

    private bool IsAuthorized(string? authorization)
    {
        const string prefix = "Bearer ";
        if (authorization is null || !authorization.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var candidate = authorization[prefix.Length..].Trim();
        var expectedBytes = Encoding.UTF8.GetBytes(_token);
        var candidateBytes = Encoding.UTF8.GetBytes(candidate);
        return expectedBytes.Length == candidateBytes.Length &&
               CryptographicOperations.FixedTimeEquals(expectedBytes, candidateBytes);
    }

    private static async Task<HttpRequest?> ReadRequestAsync(NetworkStream stream, CancellationToken cancellationToken)
    {
        using var buffer = new MemoryStream();
        var chunk = new byte[4096];
        var headerEnd = -1;

        while (headerEnd < 0 && buffer.Length < 64 * 1024)
        {
            var read = await stream.ReadAsync(chunk.AsMemory(), cancellationToken).ConfigureAwait(false);
            if (read == 0) return null;
            buffer.Write(chunk, 0, read);
            headerEnd = FindHeaderEnd(buffer.GetBuffer().AsSpan(0, checked((int)buffer.Length)));
        }

        if (headerEnd < 0) return null;
        var data = buffer.GetBuffer();
        var headerText = Encoding.ASCII.GetString(data, 0, headerEnd);
        var lines = headerText.Split(new[] { "\r\n" }, StringSplitOptions.None);
        var requestParts = lines[0].Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (requestParts.Length < 2) return null;

        var contentLength = 0;
        string? authorization = null;
        foreach (var line in lines.Skip(1))
        {
            var separator = line.IndexOf(':');
            if (separator <= 0) continue;
            var name = line[..separator].Trim();
            var value = line[(separator + 1)..].Trim();
            if (name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
            {
                if (!int.TryParse(value, out contentLength) || contentLength < 0 || contentLength > MaxRequestBytes)
                {
                    return null;
                }
            }
            else if (name.Equals("Authorization", StringComparison.OrdinalIgnoreCase))
            {
                authorization = value;
            }
        }

        var bodyStart = headerEnd + 4;
        while (buffer.Length < bodyStart + contentLength)
        {
            var read = await stream.ReadAsync(chunk.AsMemory(), cancellationToken).ConfigureAwait(false);
            if (read == 0) return null;
            buffer.Write(chunk, 0, read);
            if (buffer.Length > MaxRequestBytes + 64 * 1024) return null;
        }

        var body = Encoding.UTF8.GetString(buffer.GetBuffer(), bodyStart, contentLength);
        return new HttpRequest(
            requestParts[0].ToUpperInvariant(),
            requestParts[1],
            authorization,
            body);
    }

    private static int FindHeaderEnd(ReadOnlySpan<byte> data)
    {
        for (var index = 0; index <= data.Length - 4; index++)
        {
            if (data[index] == 13 && data[index + 1] == 10 && data[index + 2] == 13 && data[index + 3] == 10)
            {
                return index;
            }
        }
        return -1;
    }

    private static async Task WriteJsonAsync(NetworkStream stream, int statusCode, object payload)
    {
        var body = JsonSerializer.SerializeToUtf8Bytes(payload, JsonDefaults.Options);
        var reason = statusCode switch
        {
            200 => "OK",
            400 => "Bad Request",
            401 => "Unauthorized",
            404 => "Not Found",
            409 => "Conflict",
            503 => "Service Unavailable",
            _ => "Internal Server Error",
        };
        var header = Encoding.ASCII.GetBytes(
            $"HTTP/1.1 {statusCode} {reason}\r\n" +
            "Content-Type: application/json; charset=utf-8\r\n" +
            $"Content-Length: {body.Length}\r\n" +
            "Connection: close\r\n\r\n");
        using var writeDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        await stream.WriteAsync(header.AsMemory(), writeDeadline.Token).ConfigureAwait(false);
        await stream.WriteAsync(body.AsMemory(), writeDeadline.Token).ConfigureAwait(false);
    }

    public void Dispose()
    {
        _shutdown.Cancel();
        _listener.Stop();
        try { _acceptLoop?.Wait(TimeSpan.FromSeconds(1)); } catch { }
        _shutdown.Dispose();
    }

    private sealed record HttpRequest(string Method, string Path, string? Authorization, string Body);
}
