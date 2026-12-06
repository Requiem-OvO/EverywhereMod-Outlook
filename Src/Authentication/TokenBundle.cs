using System.Text.Json.Serialization;

namespace Outlook.Authentication;

/// <summary>
/// OAuth token bundle of one connected account. Persisted in the host secret store, never in plain text.
/// </summary>
public sealed class TokenBundle
{
    /// <summary>Access token used as the Bearer credential.</summary>
    public string AccessToken { get; set; } = string.Empty;

    /// <summary>Refresh token used to obtain new access tokens.</summary>
    public string? RefreshToken { get; set; }

    /// <summary>Absolute expiry of <see cref="AccessToken"/> in UTC.</summary>
    public DateTimeOffset ExpiresAt { get; set; }

    /// <summary>Granted scopes, space separated.</summary>
    public string? Scope { get; set; }

    /// <summary>Home tenant identifier reported by the token endpoint.</summary>
    public string? TenantId { get; set; }

    /// <summary>
    /// Returns whether the access token is about to expire and should be refreshed.
    /// </summary>
    public bool NeedsRefresh(TimeSpan skew) => ExpiresAt - skew <= DateTimeOffset.UtcNow;
}

/// <summary>
/// Serialization context for <see cref="TokenBundle"/>.
/// </summary>
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(TokenBundle))]
public sealed partial class TokenBundleJsonContext : JsonSerializerContext;