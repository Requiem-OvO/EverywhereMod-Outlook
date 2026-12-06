using System.Text;
using Outlook.Authentication;

namespace Outlook.Graph;

/// <summary>
/// Microsoft Graph mail operations used by the AI tools.
/// </summary>
public sealed class MailService(GraphClient client)
{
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
        var page = await client.GetAsync(
                session,
                $"/me/mailFolders?$top={Clamp(top, 1, 100)}&$select=id,displayName,totalItemCount,unreadItemCount,parentFolderId",
                GraphJsonContext.Default.GraphFolderPage,
                cancellationToken)
            .ConfigureAwait(false);

        return page.Value ?? [];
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
        var root = string.IsNullOrWhiteSpace(folderId)
            ? "/me/messages"
            : $"/me/mailFolders/{Uri.EscapeDataString(folderId)}/messages";

        var query = new StringBuilder();
        query.Append("?$top=").Append(Clamp(top, 1, 50));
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

        var page = await client.GetAsync(
                session,
                root + query,
                GraphJsonContext.Default.GraphMessagePage,
                cancellationToken)
            .ConfigureAwait(false);

        return page.Value ?? [];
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