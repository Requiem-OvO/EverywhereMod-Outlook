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
    /// Converts an ISO timestamp into the machine's local time zone.
    /// </summary>
    public static string Timestamp(string? iso) =>
        DateTimeOffset.TryParse(iso, out var value)
            ? RenderLocal(value)
            : iso ?? string.Empty;

    /// <summary>
    /// Renders a Graph date/time zone pair in the machine's local time zone.
    /// </summary>
    /// <remarks>
    /// Graph answers with the wall-clock reading plus the zone it belongs to, and often normalizes to
    /// UTC. Rendering that verbatim would make "15:00 Beijing time" appear as "07:00 UTC", so the model
    /// could report the wrong time back to the user. Converting to the local zone keeps the value
    /// aligned with how the user speaks.
    /// </remarks>
    public static string DateTime(GraphDateTimeTimeZone? value)
    {
        if (value?.DateTime is null)
        {
            return string.Empty;
        }

        return TryToInstant(value.DateTime, value.TimeZone, out var instant)
            ? RenderLocal(instant)
            : string.IsNullOrWhiteSpace(value.TimeZone)
                ? value.DateTime
                : $"{value.DateTime} ({value.TimeZone})";
    }

    /// <summary>
    /// Renders a Graph date/time pair in the machine's local time zone without naming the zone.
    /// </summary>
    /// <remarks>
    /// Used for the approval card, where the reader is the user looking at their own screen and the
    /// zone name is noise. <see cref="DateTime"/> keeps naming the zone because its reader is the
    /// model, which must be able to tell the user which time is meant.
    /// </remarks>
    public static string LocalMoment(GraphDateTimeTimeZone? value)
    {
        if (value?.DateTime is null)
        {
            return string.Empty;
        }

        if (!TryToInstant(value.DateTime, value.TimeZone, out var instant))
        {
            return value.DateTime;
        }

        var local = TimeZoneInfo.ConvertTime(instant, TimeZoneInfo.Local);
        return local.ToString("yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// Renders an instant in the machine's local time zone, always naming the zone so the model can
    /// tell the user which time is meant.
    /// </summary>
    public static string RenderLocal(DateTimeOffset instant)
    {
        var local = TimeZoneInfo.ConvertTime(instant, TimeZoneInfo.Local);
        return $"{local:yyyy-MM-dd HH:mm} ({TimeZoneInfo.Local.Id})";
    }

    /// <summary>
    /// Combines a wall-clock reading with the zone it belongs to into an absolute instant.
    /// </summary>
    /// <returns><see langword="false"/> when the zone is missing or unknown, so callers can fall back to the raw value.</returns>
    private static bool TryToInstant(string wallClock, string? timeZone, out DateTimeOffset instant)
    {
        instant = default;

        if (!System.DateTime.TryParse(
                wallClock,
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None,
                out var parsed))
        {
            return false;
        }

        var unspecified = System.DateTime.SpecifyKind(parsed, DateTimeKind.Unspecified);

        // A missing zone is ambiguous; Graph always sends one, so treat it as UTC rather than guessing local.
        if (string.IsNullOrWhiteSpace(timeZone))
        {
            instant = new DateTimeOffset(unspecified, TimeSpan.Zero);
            return true;
        }

        TimeZoneInfo zone;
        try
        {
            zone = TimeZoneInfo.FindSystemTimeZoneById(timeZone.Trim());
        }
        catch (Exception e) when (e is TimeZoneNotFoundException or InvalidTimeZoneException)
        {
            return false;
        }

        instant = new DateTimeOffset(unspecified, zone.GetUtcOffset(unspecified));
        return true;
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
    /// Parses a date/time value and keeps only its wall-clock reading, without shifting it to UTC.
    /// </summary>
    /// <remarks>
    /// Used together with <see cref="ResolveTimeZone"/>: the caller decides which time zone the
    /// wall-clock reading belongs to, so "2026-12-09T18:00:00" can mean 18:00 in the user's own zone.
    /// An explicit offset in the input is accepted and only its wall-clock component is kept.
    /// </remarks>
    public static System.DateTime ParseWallClock(string value, string parameterName)
    {
        if (System.DateTime.TryParse(
                value,
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None,
                out var parsed))
        {
            return parsed;
        }

        throw new OutlookToolException(
            $"Could not parse '{value}' for {parameterName}. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
    }

    /// <summary>
    /// Resolves a user supplied time zone into the id Microsoft Graph expects, or "UTC" when none is given.
    /// </summary>
    /// <remarks>
    /// Both Windows ids (<c>China Standard Time</c>) and IANA ids (<c>Asia/Shanghai</c>) are accepted;
    /// .NET translates between them, and the resolved id is what gets sent to Graph.
    /// </remarks>
    public static string ResolveTimeZone(string? timeZone)
    {
        if (string.IsNullOrWhiteSpace(timeZone))
        {
            return "UTC";
        }

        var id = timeZone.Trim();
        if (string.Equals(id, "UTC", StringComparison.OrdinalIgnoreCase))
        {
            return "UTC";
        }

        try
        {
            return TimeZoneInfo.FindSystemTimeZoneById(id).Id;
        }
        catch (Exception e) when (e is TimeZoneNotFoundException or InvalidTimeZoneException)
        {
            throw new OutlookToolException(
                $"Unknown time zone '{timeZone}'. Use a Windows id such as 'China Standard Time' or an IANA id such as 'Asia/Shanghai'.");
        }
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