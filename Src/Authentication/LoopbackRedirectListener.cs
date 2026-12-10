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
    /// <summary>
    /// How long the whole sign-in may take before the wait is abandoned.
    /// </summary>
    /// <remarks>
    /// Without an overall deadline a browser tab that never completes the redirect, or a client that
    /// connects and then goes silent, leaves the sequential accept loop blocked forever. The settings page
    /// starts the flow with <see cref="CancellationToken.None"/>, so nothing else would end the wait.
    /// </remarks>
    private static readonly TimeSpan SignInDeadline = TimeSpan.FromMinutes(5);

    /// <summary>
    /// How long a single accepted connection may take to deliver its request line.
    /// </summary>
    private static readonly TimeSpan ConnectionTimeout = TimeSpan.FromSeconds(30);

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
            // The IPv6 listener was never stopped or disposed before being replaced, so every sign-in
            // attempt on a host without IPv6 leaked a socket handle.
            try
            {
                listener.Stop();
            }
            catch (SocketException)
            {
                // Already closed.
            }

            listener.Dispose();

            listener = new TcpListener(IPAddress.Loopback, 0);
            try
            {
                listener.Start();
            }
            catch
            {
                listener.Dispose();
                throw;
            }
        }

        var endpoint = (IPEndPoint)listener.LocalEndpoint;
        return new LoopbackRedirectListener(listener, endpoint.Port);
    }

    /// <summary>
    /// Waits for the browser to hit the redirect URI and extracts the authorization code.
    /// </summary>
    /// <param name="expectedState">
    /// The state this flow generated. A connection whose state does not match is not the browser callback,
    /// so it is answered and ignored instead of being allowed to end the sign-in.
    /// </param>
    public async Task<LoopbackAuthorizationResult> WaitForAuthorizationAsync(
        string expectedState,
        CancellationToken cancellationToken)
    {
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(SignInDeadline);

        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();

            TcpClient client;
            try
            {
                client = await _listener.AcceptTcpClientAsync(deadline.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                throw new OutlookAuthenticationException(
                    "The sign-in was not completed in time. Start the connection again and finish it in the browser.");
            }

            using (client)
            await using (var stream = client.GetStream())
            {
                using var connectionTimeout = CancellationTokenSource.CreateLinkedTokenSource(deadline.Token);
                connectionTimeout.CancelAfter(ConnectionTimeout);

                LoopbackAuthorizationResult? result;
                try
                {
                    result = await HandleConnectionAsync(stream, expectedState, connectionTimeout.Token).ConfigureAwait(false);
                }
                catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
                {
                    // A connection that opened and then went silent must not block the accept loop; the
                    // real browser callback can still arrive on the next one.
                    continue;
                }
                catch (Exception e) when (e is UriFormatException or IOException or SocketException or InvalidOperationException)
                {
                    // Any unauthenticated local process can connect to this port. A malformed request, or a
                    // connection that is reset mid-read, must never abort a sign-in the user is completing.
                    continue;
                }

                if (result is not null)
                {
                    return result;
                }
            }
        }
    }

    /// <summary>
    /// Answers one accepted connection. Returns <see langword="null"/> when the connection carried no
    /// usable authorization, so the caller keeps waiting.
    /// </summary>
    private static async Task<LoopbackAuthorizationResult?> HandleConnectionAsync(
        NetworkStream stream,
        string expectedState,
        CancellationToken cancellationToken)
    {
        var requestLine = await ReadRequestLineAsync(stream, cancellationToken).ConfigureAwait(false);
        if (requestLine is null)
        {
            return null;
        }

        var parts = requestLine.Split(' ');
        if (parts.Length < 2 || !parts[0].Equals("GET", StringComparison.OrdinalIgnoreCase))
        {
            await TryWriteResponseAsync(stream, "400 Bad Request", LocaleKey.Outlook_Browser_InvalidRequest.I18N(), cancellationToken).ConfigureAwait(false);
            return null;
        }

        var (path, query) = SplitTarget(parts[1]);
        if (path is "/favicon.ico")
        {
            await TryWriteResponseAsync(stream, "404 Not Found", string.Empty, cancellationToken).ConfigureAwait(false);
            return null;
        }

        var parameters = ParseQuery(query);
        parameters.TryGetValue("state", out var state);

        // The state is checked before anything else is trusted. A local connection that does not carry the
        // state this flow generated is not the browser callback, so its "error" parameter must not be
        // treated as a failed sign-in and end the wait.
        if (!string.Equals(state, expectedState, StringComparison.Ordinal))
        {
            await TryWriteResponseAsync(stream, "400 Bad Request", LocaleKey.Outlook_Browser_InvalidRequest.I18N(), cancellationToken).ConfigureAwait(false);
            return null;
        }

        if (parameters.TryGetValue("error", out var error))
        {
            var description = parameters.TryGetValue("error_description", out var d) ? d : error;
            await TryWriteResponseAsync(stream, "200 OK", LocaleKey.Outlook_Browser_SignInFailed.I18N(), cancellationToken).ConfigureAwait(false);
            throw new OutlookAuthenticationException($"Authorization failed: {error}", description);
        }

        if (!parameters.TryGetValue("code", out var code) || string.IsNullOrEmpty(code))
        {
            await TryWriteResponseAsync(stream, "400 Bad Request", LocaleKey.Outlook_Browser_MissingCode.I18N(), cancellationToken).ConfigureAwait(false);
            return null;
        }

        await TryWriteResponseAsync(stream, "200 OK", LocaleKey.Outlook_Browser_SignInComplete.I18N(), cancellationToken).ConfigureAwait(false);
        return new LoopbackAuthorizationResult(code, state!);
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

    /// <summary>
    /// Writes a response, treating the write as cosmetic.
    /// </summary>
    /// <remarks>
    /// The browser may already have closed or reset the connection by the time the reply is written. Letting
    /// that failure escape discarded the authorization code that had just been captured, and the sign-in
    /// failed with a raw network error instead of redeeming a valid code.
    /// </remarks>
    private static async Task TryWriteResponseAsync(
        NetworkStream stream,
        string status,
        string message,
        CancellationToken cancellationToken)
    {
        try
        {
            await WriteResponseAsync(stream, status, message, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception e) when (e is IOException or SocketException or OperationCanceledException)
        {
            // Nothing can be done about a browser that stopped listening, and the result is already known.
        }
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