using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text;
using System.Text.RegularExpressions;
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
            // Do not enumerate the configured addresses: this runs before any permission gate, so a
            // message that lists them would hand the model the address of every account, including
            // ones the user denied all access to. The model can ask for list_accounts instead.
            var accounts = Manager.Settings.SnapshotAccounts();
            var known = accounts.Count == 0
                ? "no account is connected"
                : "the requested account is not connected";

            throw new OutlookToolException(
                string.IsNullOrWhiteSpace(account)
                    ? $"No default Outlook account is available ({known}). Ask the user to connect an account in the Outlook mod settings."
                    : $"No connected Outlook account matches the request ({known}). Call outlook_list_accounts to list the connected accounts.");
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
    /// Replaces line breaks and other control characters with a space, so untrusted text rendered into
    /// a plain text approval card cannot forge an extra "label: value" line.
    /// </summary>
    /// <remarks>
    /// The approval card detail block is a plain <c>TextBlock</c> laid out with newlines, so a subject,
    /// location or sender name containing "\n" would draw a fake row such as "To: attacker@example.com"
    /// and break informed consent. Shared with the model side on purpose: a forged line is just as
    /// misleading in a tool result. C0/C1 controls and the Unicode line/paragraph separators are
    /// flattened; anything else (including CJK and punctuation) passes through unchanged.
    /// </remarks>
    public static string Sanitize(string? value)
    {
        if (string.IsNullOrEmpty(value))
        {
            return string.Empty;
        }

        var builder = new StringBuilder(value.Length);
        foreach (var c in value)
        {
            builder.Append(char.IsControl(c) || c == '\u2028' || c == '\u2029' ? ' ' : c);
        }

        return builder.ToString();
    }

    /// <summary>
    /// Truncates long text so a single tool result cannot flood the model context, flattening control
    /// characters so the text cannot forge a line of an approval card or a tool result.
    /// </summary>
    public static string Clip(string? value, int max)
    {
        if (string.IsNullOrEmpty(value))
        {
            return string.Empty;
        }

        return Sanitize(value.Length <= max ? value : value[..max] + $"… (+{value.Length - max} chars)");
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
                .Select(r => Sanitize(r.EmailAddress?.Address ?? r.EmailAddress?.Name))
                .Where(a => !string.IsNullOrWhiteSpace(a)));
    }

    /// <summary>
    /// Renders an addressable party such as <c>From</c> or <c>Organizer</c>.
    /// </summary>
    public static string Party(GraphRecipient? recipient)
    {
        var party = Sanitize(recipient?.EmailAddress?.Address ?? recipient?.EmailAddress?.Name);
        return string.IsNullOrWhiteSpace(party) ? string.Empty : party;
    }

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
    /// The stored zone is appended whenever it differs from the local one, because the local rendering
    /// alone leaves the model guessing: an event booked as 09:00 UTC for a colleague abroad reads as
    /// 17:00 locally, and the model would otherwise have to convert back to recover what was asked for.
    /// </remarks>
    public static string DateTime(GraphDateTimeTimeZone? value)
    {
        if (value?.DateTime is null)
        {
            return string.Empty;
        }

        if (!TryToInstant(value.DateTime, value.TimeZone, out var instant))
        {
            return string.IsNullOrWhiteSpace(value.TimeZone)
                ? value.DateTime
                : $"{value.DateTime} ({value.TimeZone})";
        }

        var rendered = RenderLocal(instant);

        // Only worth saying when the two readings actually differ; repeating an identical local value
        // would just be noise in every tool result.
        var storedZone = value.TimeZone?.Trim();
        if (string.IsNullOrWhiteSpace(storedZone) || SameZone(storedZone, TimeZoneInfo.Local))
        {
            return rendered;
        }

        return $"{rendered} [stored: {Compact(value.DateTime)} {storedZone}]";
    }

    /// <summary>
    /// Trims a Graph wall-clock reading down to minutes, dropping the fractional seconds Graph adds.
    /// </summary>
    private static string Compact(string wallClock) =>
        System.DateTime.TryParse(
            wallClock,
            System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None,
            out var parsed)
            ? parsed.ToString("yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture)
            : wallClock;

    /// <summary>
    /// Tells whether a Graph time zone name denotes the given zone, tolerating the Windows/IANA mix.
    /// </summary>
    private static bool SameZone(string graphZone, TimeZoneInfo zone)
    {
        if (string.Equals(graphZone, zone.Id, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        try
        {
            return string.Equals(
                TimeZoneInfo.FindSystemTimeZoneById(graphZone).Id,
                zone.Id,
                StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception e) when (e is TimeZoneNotFoundException or InvalidTimeZoneException)
        {
            // An unknown name cannot be proven equal, so the stored value is shown rather than hidden.
            return false;
        }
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
    /// <remarks>
    /// Public so callers that must compare two <see cref="GraphDateTimeTimeZone"/> readings can do so
    /// as instants instead of as bare strings: Graph may echo a value back in a different zone than
    /// the one it was written in, which makes a textual comparison wrong.
    /// </remarks>
    public static bool TryToInstant(string wallClock, string? timeZone, out DateTimeOffset instant)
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
    /// <remarks>
    /// <c>script</c> and <c>style</c> blocks are dropped whole first: their content is never visible text
    /// (HTML mail inlines CSS everywhere), and it is also a prompt injection channel. An unclosed
    /// <c>script</c>/<c>style</c> open tag drops everything to the end of the input as well, because it
    /// would otherwise let the script-like content survive with only the tag stripped. If either pattern
    /// exceeds its match timeout, this falls back to merely stripping HTML tags (without the whole-block
    /// removal) rather than letting the call hang on attacker-controlled markup. Paragraph breaks
    /// are kept, because flattening them makes plain text bodies unreadable for the model.
    /// </remarks>
    public static string PlainText(GraphItemBody? body)
    {
        if (body?.Content is null or "")
        {
            return string.Empty;
        }

        var text = body.Content;
        if (string.Equals(body.ContentType, "html", StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                // Closed blocks first, then the unclosed tail: an open <script>/<style> with no close
                // tag would otherwise have only the tag itself removed and let its content leak to the model.
                text = ScriptStyleRegex.Replace(text, " ");
                text = UnclosedScriptStyleRegex.Replace(text, " ");
            }
            catch (RegexMatchTimeoutException)
            {
                // On a timeout fall back to tag-stripping only (done below). The content is preserved
                // rather than dropped whole, which is safer than hanging on hostile markup. Plain-text
                // bodies never enter this branch, so their behaviour is unchanged.
            }

            text = HtmlTagRegex.Replace(text, " ");
            text = System.Net.WebUtility.HtmlDecode(text);
        }

        return NormalizeParagraphs(text);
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
    /// Parses a date/time value into the wall clock reading of <paramref name="zone"/>.
    /// </summary>
    /// <remarks>
    /// A value carrying "Z" or an explicit offset denotes an instant, which is converted into
    /// <paramref name="zone"/> before its wall clock is taken. A value without an offset is treated
    /// as already being a wall clock in that zone, which is what the tools document.
    /// </remarks>
    public static System.DateTime? TryParseWallClock(string value, TimeZoneInfo zone, string parameterName)
    {
        // RoundtripKind records in Kind whether the input carried "Z" or an offset, which is the one
        // reliable way to tell an instant from a bare wall clock. Detecting it from the text instead
        // misses every form the parser also accepts: "+08" and "+8" (hour-only offsets) and a value
        // with trailing whitespace such as "…Z " all parse as instants but match no simple suffix, so
        // they were stored as a bare wall clock and landed hours away.
        if (!System.DateTime.TryParse(
                value,
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.RoundtripKind,
                out var parsed))
        {
            return null;
        }

        return parsed.Kind switch
        {
            // The input named an absolute instant, so move it onto the caller's zone before taking the
            // wall-clock reading. Kind == Local means an offset was parsed and already applied.
            System.DateTimeKind.Utc => System.TimeZoneInfo.ConvertTimeFromUtc(parsed, zone),
            System.DateTimeKind.Local => System.TimeZoneInfo.ConvertTime(parsed, zone),
            // No offset in the input: the caller already spoke in wall clock terms for this zone.
            _ => System.DateTime.SpecifyKind(parsed, System.DateTimeKind.Unspecified)
        };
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
    /// Resolves a user supplied time zone into a <see cref="TimeZoneInfo"/>, defaulting to UTC.
    /// </summary>
    public static TimeZoneInfo ResolveZoneInfo(string? timeZone)
    {
        var id = ResolveTimeZone(timeZone);
        return string.Equals(id, "UTC", StringComparison.Ordinal)
            ? TimeZoneInfo.Utc
            : TimeZoneInfo.FindSystemTimeZoneById(id);
    }

    /// <summary>
    /// Parses an optional date/time value.
    /// </summary>
    public static DateTimeOffset? ParseOptionalDateTime(string? value, string parameterName) =>
        string.IsNullOrWhiteSpace(value) ? null : ParseDateTime(value, parameterName);

    /// <summary>
    /// Collapses runs of horizontal whitespace within each line while keeping the line breaks, so
    /// paragraphs, lists and quoted blocks stay readable. Blank margins are trimmed, but the empty
    /// lines between paragraphs are preserved.
    /// </summary>
    private static string NormalizeParagraphs(string text)
    {
        var lines = text
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Split('\n')
            .Select(line => string.Join(" ", line.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)))
            .ToList();

        while (lines.Count > 0 && lines[0].Length == 0)
        {
            lines.RemoveAt(0);
        }

        while (lines.Count > 0 && lines[^1].Length == 0)
        {
            lines.RemoveAt(lines.Count - 1);
        }

        return string.Join("\n", lines);
    }

    // Compiled once and reused: allocating a fresh compiled regex per message made PlainText's cost
    // grow with the thread instead of with the text.
    private static readonly Regex HtmlTagRegex = new("<[^>]+>", RegexOptions.Compiled);

    private static readonly Regex ScriptStyleRegex = new(
        @"<(script|style)\b[^>]*>.*?</\1\s*>",
        RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline,
        TimeSpan.FromSeconds(1));

    // An open <script>/<style> without its close tag: everything from the open tag to the end of the
    // input is script-like content, so it is dropped whole just like a closed block. Without this a
    // single unclosed "<script>" lets the rest of the body flow into the model context as text.
    // The timeout guards against quadratic scans on many unclosed open tags.
    private static readonly Regex UnclosedScriptStyleRegex = new(
        @"<(script|style)\b[^>]*>.*\z",
        RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline,
        TimeSpan.FromSeconds(1));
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