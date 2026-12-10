using System.Text;
using Outlook.Authentication;

namespace Outlook.Graph;

/// <summary>
/// Microsoft Graph mail operations used by the AI tools.
/// </summary>
public sealed class MailService(GraphClient client)
{
    // Paging caps: follow @odata.nextLink at most this many extra pages, so a looping or hostile
    // nextLink can never turn a list call into an unbounded loop.
    private const int MaxPages = 10;
    private static readonly IReadOnlyDictionary<string, string> SearchHeaders =
        new Dictionary<string, string> { ["ConsistencyLevel"] = "eventual" };

    private const string SelectFields =
        "id,subject,bodyPreview,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,importance,hasAttachments,webLink,categories,parentFolderId";

    /// <summary>
    /// Lists mail folders.
    /// </summary>
    public async Task<IReadOnlyList<GraphMailFolder>> ListFoldersAsync(
        OutlookAccountSession session,
        int top,
        CancellationToken cancellationToken)
    {
        var page = await ListFoldersPagedAsync(session, top, cancellationToken).ConfigureAwait(false);
        return page.Items;
    }

    /// <summary>
    /// Lists mail folders, following <c>@odata.nextLink</c> until <paramref name="top"/> items are
    /// collected or no link remains. <see cref="GraphPageResult{T}.HasMore"/> signals that paging
    /// stopped at a cap while more items exist.
    /// </summary>
    public async Task<GraphPageResult<GraphMailFolder>> ListFoldersPagedAsync(
        OutlookAccountSession session,
        int top,
        CancellationToken cancellationToken)
    {
        var limit = Clamp(top, 1, 100);
        var items = new List<GraphMailFolder>();

        var path = $"/me/mailFolders?$top={limit}&$select=id,displayName,totalItemCount,unreadItemCount,parentFolderId";
        IReadOnlyDictionary<string, string>? headers = null;
        string? nextLink = null;
        var truncated = false;
        for (var pageIndex = 0; pageIndex < MaxPages; pageIndex++)
        {
            var page = await client.GetAsync(
                    session,
                    path,
                    GraphJsonContext.Default.GraphFolderPage,
                    cancellationToken,
                    headers)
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
        return new GraphPageResult<GraphMailFolder> { Items = items, HasMore = hasMore };
    }

    /// <summary>
    /// Lists messages of a folder (or the whole mailbox when <paramref name="folderId"/> is <see langword="null"/>),
    /// following <c>@odata.nextLink</c> from the newest message until <paramref name="skip"/> +
    /// <paramref name="top"/> items are collected or no link remains, and returns the window that starts at
    /// <paramref name="skip"/>. <see cref="GraphPageResult{T}.HasMore"/> signals that items exist beyond the
    /// returned window.
    /// </summary>
    /// <remarks>
    /// The offset is applied after collection instead of being sent to Graph. Microsoft documents <c>$skip</c>
    /// as the position counter of the mailbox that it maintains itself and that callers must not set, so a
    /// hand-written <c>$skip</c> is answered from a position Graph tracked on its own and silently returns the
    /// wrong window. A <c>$search</c> request cannot carry <c>$skip</c> at all, which is why a search drops the
    /// offset entirely.
    /// </remarks>
    public async Task<GraphPageResult<GraphMessage>> ListMessagesPagedAsync(
        OutlookAccountSession session,
        string? folderId,
        string? search,
        bool unreadOnly,
        int skip,
        int top,
        CancellationToken cancellationToken)
    {
        var root = string.IsNullOrWhiteSpace(folderId)
            ? "/me/messages"
            : $"/me/mailFolders/{Uri.EscapeDataString(folderId)}/messages";

        var hasSearch = !string.IsNullOrWhiteSpace(search);

        // A search returns at most 250 relevance-ranked messages and cannot be skipped, so any offset would
        // answer with an empty page past that point. It is dropped here for the same reason unreadOnly is,
        // and the tool tells the caller why it had no effect.
        var offset = hasSearch ? 0 : Clamp(skip, 0, 800);
        var pageSize = Clamp(top, 1, 200);
        // The returned window is cut out of this many collected items. Graph stops paging a mailbox listing
        // at 1000 items, so asking for more than that cannot produce them.
        var wanted = Math.Min(offset + pageSize, 1000);
        // A single request asks for at most 100 items even when more are needed: a larger $top makes the
        // message endpoint exceed its gateway timeout instead of answering at all.
        var requestTop = Math.Min(wanted, 100);

        var query = new StringBuilder();
        query.Append("?$top=").Append(requestTop);
        query.Append("&$select=").Append(SelectFields);

        // Graph rejects $search combined with either $orderby or $filter, so a search drops both.
        // $search already returns its matches ordered by relevance.
        var filters = new List<string>();
        if (unreadOnly && !hasSearch)
        {
            filters.Add("isRead eq false");
        }

        if (filters.Count > 0)
        {
            query.Append("&$filter=").Append(Uri.EscapeDataString(string.Join(" and ", filters)));
        }

        if (hasSearch)
        {
            query.Append("&$search=").Append(Uri.EscapeDataString($"\"{search!.Replace("\"", string.Empty)}\""));
        }
        else
        {
            query.Append("&$orderby=receivedDateTime%20desc");
        }

        var items = new List<GraphMessage>();

        var path = root + query;
        IReadOnlyDictionary<string, string>? headers = hasSearch ? SearchHeaders : null;
        string? nextLink = null;
        var truncated = false;
        for (var pageIndex = 0; pageIndex < MaxPages; pageIndex++)
        {
            var page = await client.GetAsync(
                    session,
                    path,
                    GraphJsonContext.Default.GraphMessagePage,
                    cancellationToken,
                    headers)
                .ConfigureAwait(false);
            if (page.Value is { Count: > 0 } values)
            {
                var take = wanted - items.Count;
                // Dropping items that are already in this page means the caller is not seeing everything,
                // even when no further page exists.
                if (values.Count > take)
                {
                    truncated = true;
                }

                items.AddRange(values.Take(take));
            }
            nextLink = page.OdataNextLink;
            if (string.IsNullOrWhiteSpace(nextLink) || items.Count >= wanted)
            {
                break;
            }
            path = nextLink;
        }

        // Both collection sources prove that items exist after the returned window: items dropped from a
        // page, or a link that was still unread when the loop stopped. Reporting "more" from the collection
        // total alone would claim a following page whenever skip itself consumed items.
        var hasMore = truncated || !string.IsNullOrWhiteSpace(nextLink);
        // Collecting more than the caller asked for is the price of the client side offset, so the window is
        // cut only now: skip past a mailbox shorter than the offset yields an empty page rather than an error.
        var window = items.Skip(offset).Take(pageSize).ToList();
        return new GraphPageResult<GraphMessage>
        {
            Items = window,
            HasMore = hasMore,
            // Reported so the tool describes the window it really returned: a skip beyond the supported range
            // was clamped above, and only a window that pageSize filled is followed by the next one.
            AppliedOffset = offset,
            IsWindowFull = window.Count >= pageSize
        };
    }

    /// <summary>
    /// Reads a single message including its body.
    /// </summary>
    public Task<GraphMessage> GetMessageAsync(
        OutlookAccountSession session,
        string messageId,
        CancellationToken cancellationToken) =>
        client.GetAsync(
            session,
            $"/me/messages/{Uri.EscapeDataString(messageId)}?$select={SelectFields},body",
            GraphJsonContext.Default.GraphMessage,
            cancellationToken);

    /// <summary>
    /// Reads only the fields needed to describe a message to the user, for approval prompts.
    /// </summary>
    public Task<GraphMessage> GetMessageSummaryAsync(
        OutlookAccountSession session,
        string messageId,
        CancellationToken cancellationToken) =>
        client.GetAsync(
            session,
            $"/me/messages/{Uri.EscapeDataString(messageId)}?$select=id,subject,from,receivedDateTime",
            GraphJsonContext.Default.GraphMessage,
            cancellationToken);

    /// <summary>
    /// Sends a message.
    /// </summary>
    public Task SendAsync(
        OutlookAccountSession session,
        GraphMessage message,
        CancellationToken cancellationToken) =>
        client.PostAsync(
            session,
            "/me/sendMail",
            new GraphSendMailRequest { Message = message, SaveToSentItems = true },
            cancellationToken);

    /// <summary>
    /// Creates a draft message in the Drafts folder without sending it.
    /// </summary>
    public Task<GraphMessage> CreateDraftAsync(
        OutlookAccountSession session,
        GraphMessage message,
        CancellationToken cancellationToken) =>
        client.PostAsync(session, "/me/messages", message, GraphJsonContext.Default.GraphMessage, cancellationToken);

    /// <summary>
    /// Updates the read state, categories or importance of a message.
    /// </summary>
    public Task UpdateAsync(
        OutlookAccountSession session,
        string messageId,
        GraphMessage patch,
        CancellationToken cancellationToken) =>
        client.PatchAsync(
            session,
            $"/me/messages/{Uri.EscapeDataString(messageId)}",
            patch,
            cancellationToken);

    /// <summary>
    /// Moves a message into another folder. Graph keeps the message; this is the recoverable "delete" of the mod.
    /// </summary>
    public Task<GraphMessage> MoveAsync(
        OutlookAccountSession session,
        string messageId,
        string destinationFolderId,
        CancellationToken cancellationToken) =>
        client.PostAsync(
            session,
            $"/me/messages/{Uri.EscapeDataString(messageId)}/move",
            new GraphMoveRequest { DestinationId = destinationFolderId },
            GraphJsonContext.Default.GraphMessage,
            cancellationToken);

    /// <summary>
    /// Resolves the well-known Deleted Items folder id of the mailbox.
    /// </summary>
    public Task<GraphMailFolder> GetDeletedItemsFolderAsync(
        OutlookAccountSession session,
        CancellationToken cancellationToken) =>
        client.GetAsync(
            session,
            "/me/mailFolders/deleteditems?$select=id,displayName,totalItemCount,unreadItemCount",
            GraphJsonContext.Default.GraphMailFolder,
            cancellationToken);

    private static int Clamp(int value, int min, int max) => Math.Clamp(value, min, max);
}