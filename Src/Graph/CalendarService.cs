using Outlook.Authentication;

namespace Outlook.Graph;

/// <summary>
/// Microsoft Graph calendar operations used by the AI tools.
/// </summary>
public sealed class CalendarService(GraphClient client)
{
    // Paging caps: follow @odata.nextLink at most this many extra pages, so a looping or hostile
    // nextLink can never turn a list call into an unbounded loop. Mirrors the cap in MailService.
    private const int MaxPages = 10;
    private const string SelectFields =
        "id,subject,bodyPreview,start,end,location,organizer,attendees,isAllDay,isCancelled,isReminderOn,reminderMinutesBeforeStart,isOnlineMeeting,onlineMeetingUrl,webLink,categories,sensitivity,showAs,recurrence,seriesMasterId,type";

    // Location, reminder and attendees are part of what the approval card shows and what the 403
    // recovery compares against, so they must be selected here too.
    private const string SummaryFields =
        "id,subject,start,end,isAllDay,location,isReminderOn,reminderMinutesBeforeStart,attendees";

    /// <summary>
    /// Reads only the fields needed to describe an event to the user, for approval prompts.
    /// </summary>
    public Task<GraphEvent> GetEventSummaryAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken) =>
        client.GetAsync(
            session,
            $"/me/events/{Uri.EscapeDataString(eventId)}?$select={SummaryFields}",
            GraphJsonContext.Default.GraphEvent,
            cancellationToken);

    /// <summary>
    /// Lists events in a time window.
    /// </summary>
    public async Task<IReadOnlyList<GraphEvent>> ListEventsAsync(
        OutlookAccountSession session,
        DateTimeOffset start,
        DateTimeOffset end,
        int top,
        CancellationToken cancellationToken)
    {
        var page = await ListEventsPagedAsync(session, start, end, top, cancellationToken).ConfigureAwait(false);
        return page.Items;
    }

    /// <summary>
    /// Lists events in a time window, following <c>@odata.nextLink</c> until <paramref name="top"/> items are
    /// collected or no link remains. <see cref="GraphPageResult{T}.HasMore"/> signals that paging
    /// stopped at a cap while more items exist.
    /// </summary>
    public async Task<GraphPageResult<GraphEvent>> ListEventsPagedAsync(
        OutlookAccountSession session,
        DateTimeOffset start,
        DateTimeOffset end,
        int top,
        CancellationToken cancellationToken)
    {
        var from = start.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ");
        var to = end.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ");
        var limit = Math.Clamp(top, 1, 100);

        var items = new List<GraphEvent>();

        var path = $"/me/calendarView?startDateTime={from}&endDateTime={to}&$top={limit}&$select={SelectFields}&$orderby=start/dateTime";
        string? nextLink = null;
        var truncated = false;
        for (var pageIndex = 0; pageIndex < MaxPages; pageIndex++)
        {
            var page = await client.GetAsync(
                    session,
                    path,
                    GraphJsonContext.Default.GraphEventPage,
                    cancellationToken)
                .ConfigureAwait(false);
            if (page.Value is { Count: > 0 } values)
            {
                var take = limit - items.Count;
                // Dropping items that are already in this page means the caller is not seeing everything,
                // even when no further page exists.
                if (values.Count > take)
                {
                    truncated = true;
                }

                items.AddRange(values.Take(take));
            }
            nextLink = page.OdataNextLink;
            if (string.IsNullOrWhiteSpace(nextLink) || items.Count >= limit)
            {
                break;
            }
            path = nextLink;
        }

        // A link that was never followed, or items dropped from a page, both mean the result is not exhaustive.
        var hasMore = truncated || !string.IsNullOrWhiteSpace(nextLink);
        return new GraphPageResult<GraphEvent> { Items = items, HasMore = hasMore };
    }

    /// <summary>
    /// Reads a single event including its body.
    /// </summary>
    public Task<GraphEvent> GetEventAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken) =>
        client.GetAsync(
            session,
            $"/me/events/{Uri.EscapeDataString(eventId)}?$select={SelectFields},body",
            GraphJsonContext.Default.GraphEvent,
            cancellationToken);

    /// <summary>
    /// Creates an event.
    /// </summary>
    public Task<GraphEvent> CreateEventAsync(
        OutlookAccountSession session,
        GraphEvent @event,
        CancellationToken cancellationToken) =>
        client.PostAsync(session, "/me/events", @event, GraphJsonContext.Default.GraphEvent, cancellationToken);

    /// <summary>
    /// Updates an event.
    /// </summary>
    public Task UpdateEventAsync(
        OutlookAccountSession session,
        string eventId,
        GraphEvent patch,
        CancellationToken cancellationToken) =>
        client.PatchAsync(session, $"/me/events/{Uri.EscapeDataString(eventId)}", patch, cancellationToken);

    /// <summary>
    /// Deletes an event.
    /// </summary>
    public Task DeleteEventAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken) =>
        client.DeleteAsync(session, $"/me/events/{Uri.EscapeDataString(eventId)}", cancellationToken);
}