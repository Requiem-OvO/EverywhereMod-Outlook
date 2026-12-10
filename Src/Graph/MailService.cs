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
    /// Lists messages of a folder (or the whole mailbox when <paramref name="folderId"/> is <see langword="null"/>).
    /// </summary>
    public async Task<IReadOnlyList<GraphMessage>> ListMessagesAsync(
        OutlookAccountSession session,
        string? folderId,
        string? search,
        bool unreadOnly,
        int top,
        CancellationToken cancellationToken)
    {
        var page = await ListMessagesPagedAsync(session, folderId, search, unreadOnly, top, cancellationToken).ConfigureAwait(false);
        return page.Items;
    }

    /// <summary>
    /// Lists messages of a folder (or the whole mailbox when <paramref name="folderId"/> is <see langword="null"/>),
    /// following <c>@odata.nextLink</c> until <paramref name="top"/> items are collected or no link remains.
    /// <see cref="GraphPageResult{T}.HasMore"/> signals that paging stopped at a cap while more items exist.
    /// </summary>
    public async Task<GraphPageResult<GraphMessage>> ListMessagesPagedAsync(
        OutlookAccountSession session,
        string? folderId,
        string? search,
        bool unreadOnly,
        int top,
        CancellationToken cancellationToken)
    {
        var root = string.IsNullOrWhiteSpace(folderId)
            ? "/me/messages"
            : $"/me/mailFolders/{Uri.EscapeDataString(folderId)}/messages";

        var limit = Clamp(top, 1, 50);
        var query = new StringBuilder();
        query.Append("?$top=").Append(limit);
        query.Append("&$select=").Append(SelectFields);

        var hasSearch = !string.IsNullOrWhiteSpace(search);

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
        return new GraphPageResult<GraphMessage> { Items = items, HasMore = hasMore };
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