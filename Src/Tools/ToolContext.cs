using System.Text.Json;
using System.Text.Json.Serialization;
using Outlook.Authentication;
using Outlook.Configuration;
using Outlook.Graph;

namespace Outlook.Tools;

/// <summary>
/// Resolves the account a tool call targets and enforces the configured policy.
/// Shared by every tool so behaviour is identical across them.
/// </summary>
public sealed class ToolContext(OutlookAccountManager manager, PermissionGate gate)
{
    /// <summary>The account manager.</summary>
    public OutlookAccountManager Manager { get; } = manager;

    /// <summary>The permission gate.</summary>
    public PermissionGate Gate { get; } = gate;

    /// <summary>
    /// Resolves the account and its live session, or throws a model readable error.
    /// </summary>
    public (OutlookAccountSettings Account, OutlookAccountSession Session) Resolve(string? account)
    {
        var resolved = Manager.Settings.Resolve(account);
        if (resolved is null)
        {
            var known = Manager.Settings.Accounts.Count == 0
                ? "no account is connected"
                : "known accounts: " + string.Join(", ", Manager.Settings.Accounts.Select(a => a.Address));

            throw new OutlookToolException(
                string.IsNullOrWhiteSpace(account)
                    ? $"No default Outlook account is available ({known}). Ask the user to connect an account in the Outlook mod settings."
                    : $"No connected Outlook account matches '{account}' ({known}). Call outlook_list_accounts to see the available accounts.");
        }

        var session = Manager.TryGetSession(resolved.Id)
                      ?? throw new OutlookToolException(
                          $"The Outlook account '{resolved.Address}' has no usable token. Ask the user to reconnect it in the Outlook mod settings.");

        return (resolved, session);
    }

    /// <summary>
    /// Applies the policy of a permission, asking the user through the chat UI when required.
    /// </summary>
    /// <returns>The supplementary note the user typed while approving, or <see langword="null"/>.</returns>
    public Task<string?> EnsureAllowedAsync(
        OutlookAccountSettings account,
        OutlookPermission permission,
        string summary,
        Func<CancellationToken, Task<PermissionAnswer>> ask,
        CancellationToken cancellationToken) =>
        Gate.EnsureAllowedAsync(account, permission, summary, ask, cancellationToken);
}

/// <summary>
/// A tool level failure whose message is safe to return verbatim to the model.
/// </summary>
public sealed class OutlookToolException(string message) : Exception(message);

/// <summary>
/// Helpers that render Microsoft Graph payloads into compact model readable text.
/// </summary>
public static class ToolFormatting
{
    /// <summary>
    /// Truncates long text so a single tool result cannot flood the model context.
    /// </summary>
    public static string Clip(string? value, int max)
    {
        if (string.IsNullOrEmpty(value))
        {
            return string.Empty;
        }

        return value.Length <= max ? value : value[..max] + $"… (+{value.Length - max} chars)";
    }

    /// <summary>
    /// Renders a recipient list.
    /// </summary>
    public static string Recipients(IEnumerable<GraphRecipient>? recipients)
    {
        if (recipients is null)
        {
            return string.Empty;
        }

        return string.Join(
            ", ",
            recipients
                .Select(r => r.EmailAddress?.Address ?? r.EmailAddress?.Name)
                .Where(a => !string.IsNullOrWhiteSpace(a)));
    }

    /// <summary>
    /// Renders an addressable party such as <c>From</c> or <c>Organizer</c>.
    /// </summary>
    public static string Party(GraphRecipient? recipient) =>
        recipient?.EmailAddress?.Address ?? recipient?.EmailAddress?.Name ?? string.Empty;

    /// <summary>
    /// Converts an ISO timestamp into a compact UTC representation.
    /// </summary>
    public static string Timestamp(string? iso) =>
        DateTimeOffset.TryParse(iso, out var value)
            ? value.ToUniversalTime().ToString("yyyy-MM-dd HH:mm 'UTC'")
            : iso ?? string.Empty;

    /// <summary>
    /// Renders a Graph date/time zone pair.
    /// </summary>
    public static string DateTime(GraphDateTimeTimeZone? value)
    {
        if (value?.DateTime is null)
        {
            return string.Empty;
        }

        return string.IsNullOrWhiteSpace(value.TimeZone) ? value.DateTime : $"{value.DateTime} ({value.TimeZone})";
    }

    /// <summary>
    /// Strips HTML tags from a message body so the model receives readable text.
    /// </summary>
    public static string PlainText(GraphItemBody? body)
    {
        if (body?.Content is null or "")
        {
            return string.Empty;
        }

        if (!string.Equals(body.ContentType, "html", StringComparison.OrdinalIgnoreCase))
        {
            return body.Content;
        }

        var text = HtmlTagRegex().Replace(body.Content, " ");
        text = System.Net.WebUtility.HtmlDecode(text);
        text = WhitespaceRegex().Replace(text, " ");
        return text.Trim();
    }

    /// <summary>
    /// Parses a date/time value that may be a local timestamp, an ISO timestamp or a date only.
    /// </summary>
    public static DateTimeOffset ParseDateTime(string value, string parameterName)
    {
        if (DateTimeOffset.TryParse(
                value,
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.AssumeUniversal | System.Globalization.DateTimeStyles.AdjustToUniversal,
                out var parsed))
        {
            return parsed;
        }

        throw new OutlookToolException($"Could not parse '{value}' for {parameterName}. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
    }

    /// <summary>
    /// Parses an optional date/time value.
    /// </summary>
    public static DateTimeOffset? ParseOptionalDateTime(string? value, string parameterName) =>
        string.IsNullOrWhiteSpace(value) ? null : ParseDateTime(value, parameterName);

    private static System.Text.RegularExpressions.Regex HtmlTagRegex() =>
        new("<[^>]+>", System.Text.RegularExpressions.RegexOptions.Compiled);

    private static System.Text.RegularExpressions.Regex WhitespaceRegex() =>
        new(@"\s+", System.Text.RegularExpressions.RegexOptions.Compiled);
}

/// <summary>
/// Serialization context for tool payloads returned to the model.
/// </summary>
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(ToolErrorPayload))]
public sealed partial class ToolJsonContext : JsonSerializerContext;

/// <summary>
/// Structured error returned to the model when a tool cannot complete.
/// </summary>
public sealed record ToolErrorPayload(string Error, string? Detail = null);