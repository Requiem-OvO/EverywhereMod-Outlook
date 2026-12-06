using System.Net.Http.Headers;
using System.Text.Json;
using System.Text.Json.Serialization;
using Outlook.Graph;

namespace Outlook.Authentication;

/// <summary>
/// Performs the authorization-code + PKCE flow against the Microsoft identity platform
/// and exchanges refresh tokens for new access tokens.
/// </summary>
public sealed class OutlookAuthService(HttpClient httpClient)
{
    /// <summary>
    /// Runs the interactive sign-in flow and returns a token bundle plus the account profile.
    /// </summary>
    public async Task<ConnectedAccount> ConnectAsync(
        Func<string, CancellationToken, Task> openBrowserAsync,
        CancellationToken cancellationToken)
    {
        using var listener = LoopbackRedirectListener.Start();

        var verifier = Pkce.CreateVerifier();
        var challenge = Pkce.CreateChallenge(verifier);
        var state = Pkce.CreateState();

        var authorizationUrl =
            $"{OutlookAuthOptions.AuthorizationEndpoint}" +
            $"?client_id={Uri.EscapeDataString(OutlookAuthOptions.ClientId)}" +
            "&response_type=code" +
            $"&redirect_uri={Uri.EscapeDataString(listener.RedirectUri)}" +
            $"&scope={Uri.EscapeDataString(OutlookAuthOptions.Scopes)}" +
            $"&state={Uri.EscapeDataString(state)}" +
            $"&code_challenge={Uri.EscapeDataString(challenge)}" +
            "&code_challenge_method=S256" +
            "&prompt=select_account";

        await openBrowserAsync(authorizationUrl, cancellationToken).ConfigureAwait(false);

        var authorization = await listener.WaitForAuthorizationAsync(cancellationToken).ConfigureAwait(false);
        if (!string.Equals(authorization.State, state, StringComparison.Ordinal))
        {
            throw new OutlookAuthenticationException("The sign-in response state did not match the request. The flow was aborted.");
        }

        var bundle = await RedeemAuthorizationCodeAsync(authorization.Code, verifier, listener.RedirectUri, cancellationToken)
            .ConfigureAwait(false);

        var profile = await FetchProfileAsync(bundle.AccessToken, cancellationToken).ConfigureAwait(false);
        return new ConnectedAccount(bundle, profile);
    }

    /// <summary>
    /// Exchanges a refresh token for a new access token.
    /// </summary>
    public async Task<TokenBundle> RefreshAsync(TokenBundle current, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(current.RefreshToken))
        {
            throw new OutlookAuthenticationException("This account has no refresh token. Disconnect and connect it again.");
        }

        var form = new Dictionary<string, string>
        {
            ["client_id"] = OutlookAuthOptions.ClientId,
            ["grant_type"] = "refresh_token",
            ["refresh_token"] = current.RefreshToken,
            ["scope"] = OutlookAuthOptions.Scopes
        };

        return await RequestTokenAsync(form, current, cancellationToken).ConfigureAwait(false);
    }

    private async Task<TokenBundle> RedeemAuthorizationCodeAsync(
        string code,
        string verifier,
        string redirectUri,
        CancellationToken cancellationToken)
    {
        var form = new Dictionary<string, string>
        {
            ["client_id"] = OutlookAuthOptions.ClientId,
            ["grant_type"] = "authorization_code",
            ["code"] = code,
            ["redirect_uri"] = redirectUri,
            ["code_verifier"] = verifier,
            ["scope"] = OutlookAuthOptions.Scopes
        };

        return await RequestTokenAsync(form, null, cancellationToken).ConfigureAwait(false);
    }

    private async Task<TokenBundle> RequestTokenAsync(
        Dictionary<string, string> form,
        TokenBundle? previous,
        CancellationToken cancellationToken)
    {
        using var content = new FormUrlEncodedContent(form);
        using var response = await httpClient.PostAsync(OutlookAuthOptions.TokenEndpoint, content, cancellationToken).ConfigureAwait(false);

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        TokenEndpointResponse? payload;
        try
        {
            payload = await JsonSerializer.DeserializeAsync(stream, TokenEndpointJsonContext.Default.TokenEndpointResponse, cancellationToken)
                .ConfigureAwait(false);
        }
        catch (JsonException e)
        {
            throw new OutlookAuthenticationException("The Microsoft identity platform returned an unreadable response.", e);
        }

        if (!response.IsSuccessStatusCode || payload is null || string.IsNullOrEmpty(payload.AccessToken))
        {
            var error = payload?.Error ?? "unknown_error";
            var description = payload?.ErrorDescription;

            if (string.Equals(error, "invalid_grant", StringComparison.Ordinal))
            {
                throw new OutlookAuthenticationException(
                    "The account authorization has expired or was revoked. Disconnect and connect the account again.",
                    description);
            }

            throw new OutlookAuthenticationException("The Microsoft identity platform rejected the token request", $"{error}: {description}");
        }

        return new TokenBundle
        {
            AccessToken = payload.AccessToken,
            // Microsoft may omit the refresh token on refresh; keep the previous one in that case.
            RefreshToken = string.IsNullOrEmpty(payload.RefreshToken) ? previous?.RefreshToken : payload.RefreshToken,
            ExpiresAt = DateTimeOffset.UtcNow.AddSeconds(payload.ExpiresIn <= 0 ? 3600 : payload.ExpiresIn),
            Scope = payload.Scope ?? previous?.Scope,
            TenantId = payload.TenantId ?? previous?.TenantId
        };
    }

    private async Task<GraphUser> FetchProfileAsync(string accessToken, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, $"{OutlookAuthOptions.GraphBaseUrl}/me?$select=id,displayName,mail,userPrincipalName");
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        using var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);

        if (!response.IsSuccessStatusCode)
        {
            throw new OutlookAuthenticationException($"Microsoft Graph rejected the profile request (HTTP {(int)response.StatusCode}).");
        }

        return await JsonSerializer.DeserializeAsync(stream, GraphJsonContext.Default.GraphUser, cancellationToken).ConfigureAwait(false)
               ?? throw new OutlookAuthenticationException("Microsoft Graph returned an empty profile.");
    }
}

/// <summary>
/// The outcome of a successful interactive sign-in.
/// </summary>
public sealed record ConnectedAccount(TokenBundle Tokens, GraphUser Profile)
{
    /// <summary>
    /// Stable account identifier.
    /// </summary>
    public string Id => Profile.Id ?? throw new OutlookAuthenticationException("Microsoft Graph did not return a user id.");

    /// <summary>
    /// Primary address of the account.
    /// </summary>
    public string Address => Profile.Mail ?? Profile.UserPrincipalName ?? Id;

    /// <summary>
    /// Display name of the account.
    /// </summary>
    public string DisplayName => Profile.DisplayName ?? Address;
}

internal sealed class TokenEndpointResponse
{
    public string? AccessToken { get; set; }
    public string? RefreshToken { get; set; }
    public int ExpiresIn { get; set; }
    public string? Scope { get; set; }
    public string? TenantId { get; set; }
    public string? Error { get; set; }
    public string? ErrorDescription { get; set; }
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.SnakeCaseLower)]
[JsonSerializable(typeof(TokenEndpointResponse))]
internal sealed partial class TokenEndpointJsonContext : JsonSerializerContext;