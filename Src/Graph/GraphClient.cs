using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization.Metadata;
using Outlook.Authentication;

namespace Outlook.Graph;

/// <summary>
/// Thin Microsoft Graph client. Every call obtains a fresh access token through
/// <see cref="OutlookAccountSession"/> so refresh is handled transparently.
/// </summary>
public sealed class GraphClient(HttpClient httpClient)
{
    /// <summary>
    /// Performs a GET request and deserializes the response body.
    /// </summary>
    public async Task<T> GetAsync<T>(
        OutlookAccountSession session,
        string path,
        JsonTypeInfo<T> typeInfo,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(session, HttpMethod.Get, path, null, cancellationToken).ConfigureAwait(false);
        return await ReadAsync(response, typeInfo, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Performs a GET request with additional request headers and deserializes the response body.
    /// </summary>
    public async Task<T> GetAsync<T>(
        OutlookAccountSession session,
        string path,
        JsonTypeInfo<T> typeInfo,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<string, string>? headers)
    {
        using var response = await SendAsync(session, HttpMethod.Get, path, null, cancellationToken, headers).ConfigureAwait(false);
        return await ReadAsync(response, typeInfo, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Performs a POST request with a JSON body and deserializes the response body.
    /// </summary>
    public async Task<T> PostAsync<T>(
        OutlookAccountSession session,
        string path,
        object? body,
        JsonTypeInfo<T> typeInfo,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(session, HttpMethod.Post, path, body, cancellationToken).ConfigureAwait(false);
        return await ReadAsync(response, typeInfo, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Performs a POST request with a JSON body and discards the response body.
    /// </summary>
    public async Task PostAsync(
        OutlookAccountSession session,
        string path,
        object? body,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(session, HttpMethod.Post, path, body, cancellationToken).ConfigureAwait(false);
        await EnsureSuccessAsync(response, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Performs a PATCH request with a JSON body and discards the response body.
    /// </summary>
    public async Task PatchAsync(
        OutlookAccountSession session,
        string path,
        object? body,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(session, HttpMethod.Patch, path, body, cancellationToken).ConfigureAwait(false);
        await EnsureSuccessAsync(response, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Performs a DELETE request and discards the response body.
    /// </summary>
    public async Task DeleteAsync(
        OutlookAccountSession session,
        string path,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(session, HttpMethod.Delete, path, null, cancellationToken).ConfigureAwait(false);
        await EnsureSuccessAsync(response, cancellationToken).ConfigureAwait(false);
    }

    private async Task<HttpResponseMessage> SendAsync(
        OutlookAccountSession session,
        HttpMethod method,
        string path,
        object? body,
        CancellationToken cancellationToken)
    {
        return await SendAsync(session, method, path, body, cancellationToken, null).ConfigureAwait(false);
    }

    private async Task<HttpResponseMessage> SendAsync(
        OutlookAccountSession session,
        HttpMethod method,
        string path,
        object? body,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<string, string>? headers)
    {
        var token = await session.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);

        using var request = new HttpRequestMessage(method, BuildUri(path));
        ApplyAuthAndHeaders(request, token, headers);

        if (body is not null)
        {
            request.Content = CreateContent(body);
        }

        var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);

        // A single retry after a 401: the token may have been revoked or expired slightly early. The
        // refresh is forced because the server just rejected the current token, so a token another caller
        // fetched in the meantime must not be assumed to be good enough.
        if (response.StatusCode == HttpStatusCode.Unauthorized && await session.TryRefreshAsync(cancellationToken).ConfigureAwait(false))
        {
            response.Dispose();
            var refreshed = await session.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
            using var retry = new HttpRequestMessage(method, BuildUri(path));
            retry.Headers.Authorization = new AuthenticationHeaderValue("Bearer", refreshed);
            // Preserve every header of the original request except Authorization (replaced above),
            // so custom headers such as Prefer/ConsistencyLevel survive the retry. The body is
            // rebuilt via CreateContent below because the original content stream is consumed.
            foreach (var header in request.Headers)
            {
                if (string.Equals(header.Key, "Authorization", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                // Add appends a value when the name already exists, so a multi-valued header (for
                // example two Accept values) survives the retry intact. TryAddWithoutValidation
                // would silently drop every value after the first for the same name. This copies
                // request headers only; the body is rebuilt via CreateContent, so Content-Type is
                // not affected. Add also rejects illegal names/values instead of ignoring them.
                foreach (var value in header.Value)
                {
                    retry.Headers.Add(header.Key, value);
                }
            }
            if (body is not null)
            {
                retry.Content = CreateContent(body);
            }

            response = await httpClient.SendAsync(retry, cancellationToken).ConfigureAwait(false);
        }

        return response;
    }

    private static void ApplyAuthAndHeaders(HttpRequestMessage request, string token, IReadOnlyDictionary<string, string>? headers)
    {
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        if (headers is not null)
        {
            foreach (var header in headers)
            {
                // Hard-fail reserved headers instead of letting them be silently dropped by
                // TryAddWithoutValidation (which returns false when the name already exists).
                // Authorization/Accept/Host are owned by this method; a caller-supplied copy must
                // never override them. Names containing ':' or whitespace are illegal header
                // names that TryAddWithoutValidation would otherwise accept.
                var name = header.Key;
                var hasIllegalChar = false;
                if (!string.IsNullOrEmpty(name))
                {
                    foreach (var c in name)
                    {
                        if (c == ':' || char.IsWhiteSpace(c))
                        {
                            hasIllegalChar = true;
                            break;
                        }
                    }
                }

                if (string.IsNullOrEmpty(name)
                    || hasIllegalChar
                    || string.Equals(name, "Authorization", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(name, "Accept", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(name, "Host", StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException(
                        $"Custom header '{name}' is reserved or has an invalid name. Authorization, Accept and Host are set by GraphClient and cannot be overridden.",
                        nameof(headers));
                }

                request.Headers.TryAddWithoutValidation(header.Key, header.Value);
            }
        }
    }

    private static Uri BuildUri(string path)
    {
        if (path.StartsWith("http", StringComparison.OrdinalIgnoreCase))
        {
            // Absolute URLs must stay on Microsoft Graph: attaching the bearer token to any
            // other host (for example a server-controlled @odata.nextLink) would leak it.
            // TryCreate (rather than new Uri) so a malformed server-controlled link surfaces as
            // GraphException (handled by the tool layer) instead of an unhandled UriFormatException.
            // Relative URIs are rejected: only an absolute Graph URL is trusted here.
            // The refusal message must never contain the full URI, because a nextLink carries a
            // $skiptoken in its query string that would otherwise be echoed to the model/logs.
            if (!Uri.TryCreate(path, UriKind.Absolute, out var uri) || uri is null || !uri.IsAbsoluteUri)
            {
                throw new GraphException(
                    "Refusing to send the access token: the server-provided URL failed validation.",
                    (int)HttpStatusCode.BadRequest);
            }

            var baseUri = new Uri(OutlookAuthOptions.GraphBaseUrl);
            var basePath = baseUri.AbsolutePath;
            // Port 443 is the https default: Uri.Port reports 443 even when the port was not
            // spelled out, so :8443 and friends are caught here. UserInfo must be empty so a
            // link cannot smuggle credentials, and the path must stay under the /v1.0 prefix.
            // Checking scheme/host/port (never the query) keeps the diagnostic useful without
            // leaking the $skiptoken.
            var pathOk = uri.AbsolutePath.StartsWith(basePath, StringComparison.Ordinal)
                && (uri.AbsolutePath.Length == basePath.Length || uri.AbsolutePath[basePath.Length] == '/');
            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)
                || !string.Equals(uri.Host, baseUri.Host, StringComparison.OrdinalIgnoreCase)
                || uri.Port != 443
                || !string.IsNullOrEmpty(uri.UserInfo)
                || !pathOk)
            {
                throw new GraphException(
                    $"Refusing to send the access token to a URL that failed validation ({uri.Scheme}://{uri.Host}:{uri.Port}).",
                    (int)HttpStatusCode.BadRequest);
            }
            return uri;
        }
        return new Uri(OutlookAuthOptions.GraphBaseUrl.TrimEnd('/') + "/" + path.TrimStart('/'));
    }

    private static HttpContent CreateContent(object body)
    {
        var json = body switch
        {
            GraphMessage message => JsonSerializer.Serialize(message, GraphJsonContext.Default.GraphMessage),
            GraphEvent @event => JsonSerializer.Serialize(@event, GraphJsonContext.Default.GraphEvent),
            GraphSendMailRequest send => JsonSerializer.Serialize(send, GraphJsonContext.Default.GraphSendMailRequest),
            GraphMoveRequest move => JsonSerializer.Serialize(move, GraphJsonContext.Default.GraphMoveRequest),
            _ => throw new ArgumentOutOfRangeException(nameof(body), body.GetType().FullName, "Unsupported Graph request body.")
        };

        return new StringContent(json, Encoding.UTF8, "application/json");
    }

    private static async Task<T> ReadAsync<T>(
        HttpResponseMessage response,
        JsonTypeInfo<T> typeInfo,
        CancellationToken cancellationToken)
    {
        await EnsureSuccessAsync(response, cancellationToken).ConfigureAwait(false);
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        var result = await JsonSerializer.DeserializeAsync(stream, typeInfo, cancellationToken).ConfigureAwait(false);
        return result ?? throw new GraphException("Microsoft Graph returned an empty response.", (int)response.StatusCode);
    }

    private static async Task EnsureSuccessAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        if (response.IsSuccessStatusCode)
        {
            return;
        }

        string? code = null;
        string? message = null;

        try
        {
            await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
            var error = await JsonSerializer.DeserializeAsync(stream, GraphJsonContext.Default.GraphErrorBody, cancellationToken).ConfigureAwait(false);
            code = error?.Error?.Code;
            message = error?.Error?.Message;
        }
        catch (OperationCanceledException)
        {
            // Host cancellation must propagate; it is not a Graph error and must never be wrapped.
            throw;
        }
        // Only expected error-body failures are swallowed so the caller still sees the original
        // HTTP status (403/404 handling depends on it). Anything else (OutOfMemoryException,
        // ObjectDisposedException, ...) must propagate instead of being misreported as a Graph error.
        catch (Exception e) when (e is JsonException or IOException or InvalidOperationException)
        {
            // Reading the error body can fail with malformed JSON, a broken stream or disposed
            // content. Fall through to the generic message below.
        }

        var status = (int)response.StatusCode;
        // When the message is missing but the error code was read, keep the code in the text so
        // the failure is still diagnosable; the code itself is also passed through below.
        var text = !string.IsNullOrWhiteSpace(message)
            ? $"Microsoft Graph request failed with HTTP {status}: {message}"
            : string.IsNullOrWhiteSpace(code)
                ? $"Microsoft Graph request failed with HTTP {status}."
                : $"Microsoft Graph request failed with HTTP {status} (error code: {code}).";

        // A 403 on a write is very often not a permission problem at all: Microsoft rejects the
        // attendee notification of a calendar event while still applying the write itself. Guessing
        // "missing consent" here sent the model down the wrong path, so only state what is certain
        // and let the caller decide, because only it knows whether the write actually landed.
        if (status == 403)
        {
            text += " The account may not have consented to the required Microsoft Graph permissions, "
                + "or Microsoft may have rejected an attendee notification while still applying the change.";
        }

        throw new GraphException(text, status, code);
    }
}