using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace WordLiveBridge;

internal sealed record BridgeCommand(string Action, JsonElement Args);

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
    private const int Port = 8766;
    private const int MaxRequestBytes = 4 * 1024 * 1024;
    private readonly Func<BridgeCommand, Task<object>> _execute;
    private readonly string _token;
    private readonly TcpListener _listener = new(IPAddress.Loopback, Port);
    private readonly CancellationTokenSource _shutdown = new();
    private Task? _acceptLoop;
    private int _pendingCommands;
    internal int PendingCommands => Volatile.Read(ref _pendingCommands);

    internal BridgeServer(Func<BridgeCommand, Task<object>> execute)
    {
        _execute = execute;
        _token = TokenStore.GetOrCreate();
    }

    internal void Start()
    {
        _listener.Start();
        _acceptLoop = Task.Run(AcceptLoopAsync);
    }

    private async Task AcceptLoopAsync()
    {
        while (!_shutdown.IsCancellationRequested)
        {
            try
            {
                var client = await _listener.AcceptTcpClientAsync(_shutdown.Token).ConfigureAwait(false);
                _ = Task.Run(() => HandleClientAsync(client));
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

    private async Task HandleClientAsync(TcpClient client)
    {
        using (client)
        using (var stream = client.GetStream())
        {
            try
            {
                var request = await ReadRequestAsync(stream, _shutdown.Token).ConfigureAwait(false);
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
                Interlocked.Increment(ref _pendingCommands);
                try
                {
                    var result = await _execute(new BridgeCommand(action, args)).ConfigureAwait(false);
                    await WriteJsonAsync(stream, 200, new { ok = true, result }).ConfigureAwait(false);
                }
                finally
                {
                    Interlocked.Decrement(ref _pendingCommands);
                }
            }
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
            _ => "Internal Server Error",
        };
        var header = Encoding.ASCII.GetBytes(
            $"HTTP/1.1 {statusCode} {reason}\r\n" +
            "Content-Type: application/json; charset=utf-8\r\n" +
            $"Content-Length: {body.Length}\r\n" +
            "Connection: close\r\n\r\n");
        await stream.WriteAsync(header).ConfigureAwait(false);
        await stream.WriteAsync(body).ConfigureAwait(false);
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
