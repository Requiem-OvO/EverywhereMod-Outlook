using System.Text.Json.Serialization;

namespace Outlook.Configuration;

/// <summary>
/// The six independently configurable capabilities of the mod.
/// </summary>
[JsonConverter(typeof(JsonStringEnumConverter<OutlookPermission>))]
public enum OutlookPermission
{
    /// <summary>Reading calendar events.</summary>
    CalendarRead,

    /// <summary>Creating, updating and deleting calendar events.</summary>
    CalendarWrite,

    /// <summary>Reading mail folders and messages.</summary>
    MailRead,

    /// <summary>Sending mail.</summary>
    MailSend,

    /// <summary>Modifying mail (read state, categories, moving between folders).</summary>
    MailWrite,

    /// <summary>Deleting mail (moving to the Deleted Items folder).</summary>
    MailDelete
}

/// <summary>
/// The policy applied to a single <see cref="OutlookPermission"/>.
/// </summary>
[JsonConverter(typeof(JsonStringEnumConverter<PermissionLevel>))]
public enum PermissionLevel
{
    /// <summary>The operation is executed without asking.</summary>
    AlwaysAllow,

    /// <summary>The user is asked in the chat window before every operation.</summary>
    Ask,

    /// <summary>The operation is always refused.</summary>
    AlwaysDeny
}

/// <summary>
/// Default policies for <see cref="OutlookPermission"/>.
/// </summary>
public static class OutlookPermissionCatalog
{
    /// <summary>
    /// The default policy applied to a freshly connected account.
    /// </summary>
    public static PermissionLevel GetDefault(OutlookPermission permission) => permission switch
    {
        OutlookPermission.CalendarRead => PermissionLevel.AlwaysAllow,
        OutlookPermission.CalendarWrite => PermissionLevel.Ask,
        OutlookPermission.MailRead => PermissionLevel.AlwaysAllow,
        OutlookPermission.MailSend => PermissionLevel.Ask,
        OutlookPermission.MailWrite => PermissionLevel.Ask,
        OutlookPermission.MailDelete => PermissionLevel.Ask,
        _ => PermissionLevel.Ask
    };

    /// <summary>
    /// All permissions in display order.
    /// </summary>
    public static IReadOnlyList<OutlookPermission> All { get; } = new[]
    {
        OutlookPermission.CalendarRead,
        OutlookPermission.CalendarWrite,
        OutlookPermission.MailRead,
        OutlookPermission.MailSend,
        OutlookPermission.MailWrite,
        OutlookPermission.MailDelete
    };
}