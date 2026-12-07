using System.Net;
using System.Net.Sockets;
using System.Text;
using Everywhere.I18N;
using Outlook.I18N;

namespace Outlook.Authentication;

/// <summary>
/// The result of waiting for the OAuth redirect.
/// </summary>
public sealed record LoopbackAuthorizationResult(string Code, string State);

/// <summary>
/// A single-use loopback HTTP listener bound to the local machine only.
/// It accepts exactly one authorization redirect, answers the browser with a small HTML page and then closes.
/// </summary>
public sealed class LoopbackRedirectListener : IDisposable
{
    private readonly TcpListener _listener;
    private int _isDisposed;

    private LoopbackRedirectListener(TcpListener listener, int port)
    {
        _listener = listener;
        Port = port;
        RedirectUri = $"http://localhost:{port}/";
    }

    /// <summary>
    /// The loopback port the listener is bound to.
    /// </summary>
    public int Port { get; }

    /// <summary>
    /// The redirect URI to hand to the authorization endpoint.
    /// </summary>
    public string RedirectUri { get; }

    /// <summary>
    /// Binds a new listener to an ephemeral loopback port.
    /// </summary>
    public static LoopbackRedirectListener Start()
    {
        // Bind to loopback only. IPv6 loopback also accepts IPv4-mapped connections on dual-stack hosts.
        var listener = new TcpListener(IPAddress.IPv6Loopback, 0);
        try
        {
            listener.Server.DualMode = true;
        }
        catch (SocketException)
        {
            // IPv6 unavailable or dual mode unsupported; fall back to IPv4 loopback below.
        }

        try
        {
            listener.Start();
        }
        catch (SocketException)
        {
            listener = new TcpListener(IPAddress.Loopback, 0);
            listener.Start();
        }

        var endpoint = (IPEndPoint)listener.LocalEndpoint;
        return new LoopbackRedirectListener(listener, endpoint.Port);
    }

    /// <summary>
    /// Waits for the browser to hit the redirect URI and extracts the authorization code.
    /// </summary>
    public async Task<LoopbackAuthorizationResult> WaitForAuthorizationAsync(CancellationToken cancellationToken)
    {
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();

            using var client = await _listener.AcceptTcpClientAsync(cancellationToken).ConfigureAwait(false);
            await using var stream = client.GetStream();

            var requestLine = await ReadRequestLineAsync(stream, cancellationToken).ConfigureAwait(false);
            if (requestLine is null)
            {
                continue;
            }

            var parts = requestLine.Split(' ');
            if (parts.Length < 2 || !parts[0].Equals("GET", StringComparison.OrdinalIgnoreCase))
            {
                await WriteResponseAsync(stream, "400 Bad Request", LocaleKey.Outlook_Browser_InvalidRequest.I18N(), cancellationToken).ConfigureAwait(false);
                continue;
            }

            var (path, query) = SplitTarget(parts[1]);
            if (path is "/favicon.ico")
            {
                await WriteResponseAsync(stream, "404 Not Found", string.Empty, cancellationToken).ConfigureAwait(false);
                continue;
            }

            var parameters = ParseQuery(query);
            if (parameters.TryGetValue("error", out var error))
            {
                var description = parameters.TryGetValue("error_description", out var d) ? d : error;
                await WriteResponseAsync(stream, "200 OK", LocaleKey.Outlook_Browser_SignInFailed.I18N(), cancellationToken).ConfigureAwait(false);
                throw new OutlookAuthenticationException($"Authorization failed: {error}", description);
            }

            if (!parameters.TryGetValue("code", out var code) || string.IsNullOrEmpty(code))
            {
                await WriteResponseAsync(stream, "400 Bad Request", LocaleKey.Outlook_Browser_MissingCode.I18N(), cancellationToken).ConfigureAwait(false);
                continue;
            }

            parameters.TryGetValue("state", out var state);
            await WriteResponseAsync(stream, "200 OK", LocaleKey.Outlook_Browser_SignInComplete.I18N(), cancellationToken).ConfigureAwait(false);
            return new LoopbackAuthorizationResult(code, state ?? string.Empty);
        }
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        try
        {
            _listener.Stop();
        }
        catch (SocketException)
        {
            // Already closed.
        }

        _listener.Dispose();
    }

    private static async Task<string?> ReadRequestLineAsync(NetworkStream stream, CancellationToken cancellationToken)
    {
        var buffer = new byte[8192];
        var total = 0;

        while (total < buffer.Length)
        {
            var read = await stream.ReadAsync(buffer.AsMemory(total, buffer.Length - total), cancellationToken).ConfigureAwait(false);
            if (read <= 0)
            {
                return null;
            }

            total += read;

            var headerEnd = IndexOfHeaderEnd(buffer, total);
            if (headerEnd < 0)
            {
                continue;
            }

            var text = Encoding.ASCII.GetString(buffer, 0, headerEnd);
            var lineEnd = text.IndexOf("\r\n", StringComparison.Ordinal);
            return lineEnd < 0 ? text : text[..lineEnd];
        }

        return null;
    }

    private static int IndexOfHeaderEnd(byte[] buffer, int length)
    {
        for (var i = 0; i + 3 < length; i++)
        {
            if (buffer[i] == (byte)'\r' && buffer[i + 1] == (byte)'\n' && buffer[i + 2] == (byte)'\r' && buffer[i + 3] == (byte)'\n')
            {
                return i;
            }
        }

        return -1;
    }

    private static (string Path, string Query) SplitTarget(string target)
    {
        var index = target.IndexOf('?');
        return index < 0 ? (target, string.Empty) : (target[..index], target[(index + 1)..]);
    }

    private static Dictionary<string, string> ParseQuery(string query)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrEmpty(query))
        {
            return result;
        }

        foreach (var pair in query.Split('&', StringSplitOptions.RemoveEmptyEntries))
        {
            var separator = pair.IndexOf('=');
            var key = separator < 0 ? pair : pair[..separator];
            var value = separator < 0 ? string.Empty : pair[(separator + 1)..];
            result[Uri.UnescapeDataString(key)] = Uri.UnescapeDataString(value);
        }

        return result;
    }

    private static async Task WriteResponseAsync(
        NetworkStream stream,
        string status,
        string message,
        CancellationToken cancellationToken)
    {
        var body = Encoding.UTF8.GetBytes(
            $"""
             <!doctype html><html><head><meta charset="utf-8"><title>Everywhere · Outlook</title></head>
             <body style="font-family:system-ui,sans-serif;padding:48px;text-align:center">
             <h2>{WebUtility.HtmlEncode(message)}</h2>
             </body></html>
             """);

        var header = Encoding.ASCII.GetBytes(
            $"HTTP/1.1 {status}\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {body.Length}\r\nCache-Control: no-store\r\nConnection: close\r\n\r\n");

        await stream.WriteAsync(header, cancellationToken).ConfigureAwait(false);
        await stream.WriteAsync(body, cancellationToken).ConfigureAwait(false);
        await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
    }
}