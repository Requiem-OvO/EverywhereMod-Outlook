using System.Text.Json.Serialization;

namespace Outlook.Graph;

/// <summary>
/// Minimal Microsoft Graph payload shapes used by the mod. Only the fields the tools expose are declared.
/// </summary>
public sealed class GraphUser
{
    public string? Id { get; set; }
    public string? DisplayName { get; set; }
    public string? Mail { get; set; }
    public string? UserPrincipalName { get; set; }
}

public sealed class GraphEmailAddress
{
    public string? Name { get; set; }
    public string? Address { get; set; }
}

public sealed class GraphRecipient
{
    public GraphEmailAddress? EmailAddress { get; set; }
}

public sealed class GraphItemBody
{
    public string? ContentType { get; set; }
    public string? Content { get; set; }
}

public sealed class GraphMessage
{
    public string? Id { get; set; }
    public string? Subject { get; set; }
    public string? BodyPreview { get; set; }
    public GraphItemBody? Body { get; set; }
    public GraphRecipient? From { get; set; }
    public List<GraphRecipient>? ToRecipients { get; set; }
    public List<GraphRecipient>? CcRecipients { get; set; }
    public List<GraphRecipient>? BccRecipients { get; set; }
    public string? ReceivedDateTime { get; set; }
    public string? SentDateTime { get; set; }
    public bool? IsRead { get; set; }
    public bool? IsDraft { get; set; }
    public string? Importance { get; set; }
    public bool? HasAttachments { get; set; }
    public string? WebLink { get; set; }
    public List<string>? Categories { get; set; }
    public string? ParentFolderId { get; set; }
}

public sealed class GraphMailFolder
{
    public string? Id { get; set; }
    public string? DisplayName { get; set; }
    public int? TotalItemCount { get; set; }
    public int? UnreadItemCount { get; set; }
    public string? ParentFolderId { get; set; }
}

public sealed class GraphDateTimeTimeZone
{
    public string? DateTime { get; set; }
    public string? TimeZone { get; set; }
}

public sealed class GraphLocation
{
    public string? DisplayName { get; set; }
    public string? LocationEmailAddress { get; set; }
    public string? UniqueId { get; set; }
}

public sealed class GraphAttendee
{
    public GraphEmailAddress? EmailAddress { get; set; }
    public string? Type { get; set; }
    public GraphResponseStatus? Status { get; set; }
}

public sealed class GraphResponseStatus
{
    public string? Response { get; set; }
    public string? Time { get; set; }
}

public sealed class GraphRecurrencePattern
{
    public string? Type { get; set; }
    public int? Interval { get; set; }
    public List<string>? DaysOfWeek { get; set; }
    public int? DayOfMonth { get; set; }
    // Graph sends a dayOfWeek enum name here (for example "sunday"), not a number. Typing it as int
    // made the deserializer throw on every weekly recurrence, which broke reading such events.
    public string? FirstDayOfWeek { get; set; }
    public string? Index { get; set; }
    public int? Month { get; set; }
}

public sealed class GraphRecurrenceRange
{
    public string? Type { get; set; }
    public string? StartDate { get; set; }
    public string? EndDate { get; set; }
    public int? NumberOfOccurrences { get; set; }
    public string? RecurrenceTimeZone { get; set; }
}

public sealed class GraphRecurrence
{
    public GraphRecurrencePattern? Pattern { get; set; }
    public GraphRecurrenceRange? Range { get; set; }
}

public sealed class GraphEvent
{
    public string? Id { get; set; }
    public string? Subject { get; set; }
    public GraphItemBody? Body { get; set; }
    public string? BodyPreview { get; set; }
    public GraphDateTimeTimeZone? Start { get; set; }
    public GraphDateTimeTimeZone? End { get; set; }
    public GraphLocation? Location { get; set; }
    public List<GraphAttendee>? Attendees { get; set; }
    public GraphRecipient? Organizer { get; set; }
    public bool? IsAllDay { get; set; }
    public bool? IsCancelled { get; set; }
    /// <summary>Whether a reminder is armed. Writing <see cref="ReminderMinutesBeforeStart"/> alone has no effect.</summary>
    public bool? IsReminderOn { get; set; }
    /// <summary>Minutes before the start at which the reminder fires. Graph accepts 0 to 42300.</summary>
    public int? ReminderMinutesBeforeStart { get; set; }
    public bool? IsOnlineMeeting { get; set; }
    public string? OnlineMeetingUrl { get; set; }
    public string? WebLink { get; set; }
    public string? ChangeKey { get; set; }
    /// <summary>Graph returns this as a string collection, for example <c>["Red category"]</c>.</summary>
    public List<string>? Categories { get; set; }
    public string? Sensitivity { get; set; }
    public string? ShowAs { get; set; }
    public GraphRecurrence? Recurrence { get; set; }
    public string? SeriesMasterId { get; set; }
    public string? Type { get; set; }
    public string? Uid { get; set; }
    public string? CreatedDateTime { get; set; }
    public string? LastModifiedDateTime { get; set; }
}

public sealed class GraphMessagePage
{
    public List<GraphMessage>? Value { get; set; }
    [JsonPropertyName("@odata.nextLink")]
    public string? OdataNextLink { get; set; }
}

public sealed class GraphFolderPage
{
    public List<GraphMailFolder>? Value { get; set; }
    [JsonPropertyName("@odata.nextLink")]
    public string? OdataNextLink { get; set; }
}

public sealed class GraphEventPage
{
    public List<GraphEvent>? Value { get; set; }
    [JsonPropertyName("@odata.nextLink")]
    public string? OdataNextLink { get; set; }
}

/// <summary>
/// Accumulated list result after following <c>@odata.nextLink</c> pages. <see cref="HasMore"/> tells the
/// caller that paging stopped at a cap (item count or page count) while further pages remained, so a
/// plain item count must not be presented as the complete result.
/// </summary>
/// <typeparam name="T">The item type of the list.</typeparam>
public sealed class GraphPageResult<T>
{
    /// <summary>The items collected from every fetched page, never more than the requested <c>top</c>.</summary>
    public IReadOnlyList<T> Items { get; init; } = [];

    /// <summary>Whether more items exist beyond <see cref="Items"/>.</summary>
    public bool HasMore { get; init; }

    /// <summary>
    /// The offset that was actually applied to <see cref="Items"/>. A caller that asked for more than the
    /// service allows gets a smaller value here than the one it passed in, so every decision about the
    /// returned window must read this rather than the requested offset.
    /// </summary>
    public int AppliedOffset { get; init; }

    /// <summary>
    /// Whether <see cref="Items"/> filled the requested page size, which means the next window starts right
    /// after it. A short window means paging ended before the page size was reached, so the items beyond it
    /// are read by widening the same window instead of by moving past it.
    /// </summary>
    public bool IsWindowFull { get; init; }
}

public sealed class GraphErrorDetail
{
    public string? Code { get; set; }
    public string? Message { get; set; }
}

public sealed class GraphErrorBody
{
    public GraphErrorDetail? Error { get; set; }
}

public sealed class GraphSendMailRequest
{
    public GraphMessage? Message { get; set; }
    public bool SaveToSentItems { get; set; } = true;
}

public sealed class GraphMoveRequest
{
    public string? DestinationId { get; set; }
}

/// <summary>
/// Mod-owned serialization context for all Microsoft Graph payloads.
/// </summary>
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(GraphUser))]
[JsonSerializable(typeof(GraphMessage))]
[JsonSerializable(typeof(GraphMailFolder))]
[JsonSerializable(typeof(GraphEvent))]
[JsonSerializable(typeof(GraphMessagePage))]
[JsonSerializable(typeof(GraphFolderPage))]
[JsonSerializable(typeof(GraphEventPage))]
[JsonSerializable(typeof(GraphErrorBody))]
[JsonSerializable(typeof(GraphSendMailRequest))]
[JsonSerializable(typeof(GraphMoveRequest))]
public sealed partial class GraphJsonContext : JsonSerializerContext;