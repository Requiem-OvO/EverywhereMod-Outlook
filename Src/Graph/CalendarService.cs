using Outlook.Authentication;

namespace Outlook.Graph;

/// <summary>
/// Microsoft Graph calendar operations used by the AI tools.
/// </summary>
public sealed class CalendarService(GraphClient client)
{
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
        var from = start.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ");
        var to = end.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ");

        var page = await client.GetAsync(
                session,
                $"/me/calendarView?startDateTime={from}&endDateTime={to}&$top={Math.Clamp(top, 1, 100)}&$select={SelectFields}&$orderby=start/dateTime",
                GraphJsonContext.Default.GraphEventPage,
                cancellationToken)
            .ConfigureAwait(false);

        return page.Value ?? [];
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