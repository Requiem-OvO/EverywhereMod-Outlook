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
        var token = await session.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);

        using var request = new HttpRequestMessage(method, BuildUri(path));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        if (body is not null)
        {
            request.Content = CreateContent(body);
        }

        var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);

        // A single retry after a 401: the token may have been revoked or expired slightly early.
        if (response.StatusCode == HttpStatusCode.Unauthorized && await session.TryRefreshAsync(cancellationToken).ConfigureAwait(false))
        {
            response.Dispose();
            var refreshed = await session.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
            using var retry = new HttpRequestMessage(method, BuildUri(path));
            retry.Headers.Authorization = new AuthenticationHeaderValue("Bearer", refreshed);
            retry.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            if (body is not null)
            {
                retry.Content = CreateContent(body);
            }

            response = await httpClient.SendAsync(retry, cancellationToken).ConfigureAwait(false);
        }

        return response;
    }

    private static Uri BuildUri(string path) =>
        path.StartsWith("http", StringComparison.OrdinalIgnoreCase)
            ? new Uri(path)
            : new Uri(OutlookAuthOptions.GraphBaseUrl.TrimEnd('/') + "/" + path.TrimStart('/'));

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
        catch (Exception e) when (e is JsonException or NotSupportedException)
        {
            // Fall through to the generic message below.
        }

        var status = (int)response.StatusCode;
        var text = string.IsNullOrWhiteSpace(message)
            ? $"Microsoft Graph request failed with HTTP {status}."
            : $"Microsoft Graph request failed with HTTP {status}: {message}";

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