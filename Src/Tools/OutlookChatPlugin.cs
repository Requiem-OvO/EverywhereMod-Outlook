using System.ComponentModel;
using System.Globalization;
using System.Text;
using System.Text.Json;
using DynamicData;
using Everywhere.Chat.Permissions;
using Everywhere.Chat.Plugins;
using Everywhere.Harness;
using Everywhere.I18N;
using Outlook.Authentication;
using Outlook.Configuration;
using Outlook.Graph;
using Outlook.I18N;
using Tabler.Avalonia;

namespace Outlook.Tools;

/// <summary>
/// Exposes Outlook mail and calendar tools to Everywhere assistants.
/// Every tool declares <see cref="ChatFunctionPermissions.None"/> and installs
/// <see cref="ChatPlugin{TChatFunction}.BypassPermissionConsentHook"/> so the host tool approval layer
/// never prompts; the mod's own per-account policy is the single approval surface.
/// </summary>
public sealed class OutlookChatPlugin : ModChatPlugin
{
    /// <inheritdoc />
    public override IDynamicLocaleKey HeaderKey { get; } = new DynamicLocaleKey(LocaleKey.Outlook_PluginHeader);

    /// <inheritdoc />
    public override IDynamicLocaleKey DescriptionKey { get; } = new DynamicLocaleKey(LocaleKey.Outlook_PluginDescription);

    /// <inheritdoc />
    public override TablerIconKind? Icon => TablerIconKind.Mail;

    /// <summary>
    /// Shows the same icon the mod list uses. The host prefers this over <see cref="Icon"/>; the
    /// Tabler glyph stays as the fallback for when the embedded asset cannot be read.
    /// </summary>
    public override ChatPluginBeautifulIcon? BeautifulIcon { get; } = LoadBeautifulIcon();

    /// <summary>
    /// Reads Assets/Icon.svg from the embedded resources and wraps it as an SVG icon payload.
    /// </summary>
    private static ChatPluginBeautifulIcon? LoadBeautifulIcon()
    {
        try
        {
            using var stream = typeof(OutlookChatPlugin).Assembly.GetManifestResourceStream("Outlook.Assets.Icon.svg");
            return stream is null
                ? null
                : ChatPluginBeautifulIcon.FromStream(stream, ChatPluginImageFormat.Svg);
        }
        catch (Exception)
        {
            // A missing or unreadable icon must never stop the tools from loading.
            return null;
        }
    }

    public OutlookChatPlugin(ToolContext toolContext)
        : base("outlook")
    {
        Context = toolContext;
        Mail = new MailService(toolContext.Manager.Graph);
        Calendar = new CalendarService(toolContext.Manager.Graph);

        Add(ListAccounts);
        Add(ListFolders);
        Add(ListMessages);
        Add(ReadMessage);
        Add(SendMail);
        Add(CreateDraft);
        Add(UpdateMessage);
        Add(DeleteMessage);
        Add(ListEvents);
        Add(ReadEvent);
        Add(CreateEvent);
        Add(UpdateEvent);
        Add(DeleteEvent);
    }

    private ToolContext Context { get; }

    private MailService Mail { get; }

    private CalendarService Calendar { get; }

    private void Add(Delegate method) =>
        _functionsSource.Add(new NativeChatFunction(
            method,
            ChatFunctionPermissions.None,
            TablerIconKind.Mail,
            canBypassApproval: false,
            isExperimental: false,
            supportsParallelInvoke: false,
            supportsBackgrounding: false,
            outputSpillOptions: null,
            beforeCallHook: null,
            permissionConsentHook: BypassPermissionConsentHook,
            functionName: null,
            description: null,
            headerKey: null,
            descriptionKey: null,
            jsonSerializerOptions: null));

    // ---------------------------------------------------------------- accounts

    [ChatFunction("outlook_list_accounts")]
    [Description("Lists the Outlook accounts connected to the Outlook mod, and which one is the default. Call this first when the user refers to 'my mail' without naming an account.")]
    private Task<string> ListAccounts(CancellationToken cancellationToken = default)
    {
        var settings = Context.Manager.Settings;
        if (settings.Accounts.Count == 0)
        {
            return Task.FromResult("No Outlook account is connected. Ask the user to connect one in the Outlook mod settings.");
        }

        var builder = new StringBuilder();
        builder.AppendLine($"Connected Outlook accounts ({settings.Accounts.Count}):");
        foreach (var account in settings.Accounts)
        {
            var isDefault = string.Equals(account.Id, settings.DefaultAccountId, StringComparison.OrdinalIgnoreCase);
            var connected = Context.Manager.TryGetSession(account.Id) is not null;
            builder.AppendLine($"- {account.Address}{(isDefault ? " (default)" : string.Empty)}{(connected ? string.Empty : " [token missing, reconnect required]")}");
        }

        return Task.FromResult(builder.ToString().TrimEnd());
    }

    // ---------------------------------------------------------------- mail read

    [ChatFunction("outlook_list_folders")]
    [Description("Lists the mail folders of an Outlook mailbox with message and unread counts. Use the returned folder id with outlook_list_messages.")]
    private async Task<string> ListFolders(
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [Description("Maximum number of folders to return (1-100).")] int top = 25,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            var (accountSettings, session) = Context.Resolve(account);
            var summary = Detail(Field(LocaleKey.Outlook_Field_Account, accountSettings.Address));
            await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailRead,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_ListFolders.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var folders = await Mail.ListFoldersAsync(session, top, ct).ConfigureAwait(false);
            if (folders.Count == 0)
            {
                return "This mailbox has no mail folders.";
            }

            var builder = new StringBuilder();
            builder.AppendLine($"Mail folders of {accountSettings.Address} ({folders.Count}):");
            foreach (var folder in folders)
            {
                builder.AppendLine($"- id={folder.Id} | {folder.DisplayName} | total={folder.TotalItemCount ?? 0} | unread={folder.UnreadItemCount ?? 0}");
            }

            return builder.ToString().TrimEnd();
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_list_messages")]
    [Description("Lists Outlook messages, newest first. Supports a full-text search and an unread-only filter. Returns message ids for outlook_read_message and outlook_update_message. Search and unreadOnly cannot be combined; search wins and results are ordered by relevance rather than by date.")]
    private async Task<string> ListMessages(
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [Description("Mail folder id from outlook_list_folders. Omit to search the whole mailbox.")] string? folderId = null,
        [Description("Full-text search keywords, for example a sender name or subject fragment.")] string? search = null,
        [Description("When true, only unread messages are returned.")] bool unreadOnly = false,
        [Description("Maximum number of messages to return (1-50).")] int top = 20,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            var (accountSettings, session) = Context.Resolve(account);
            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Search, search),
                Field(LocaleKey.Outlook_Field_Folder, folderId is { Length: > 0 } ? Shorten(folderId) : null),
                unreadOnly ? LocaleKey.Outlook_Field_UnreadOnly.I18N() : null);
            await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailRead,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_ListMessages.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var messages = await Mail.ListMessagesAsync(session, folderId, search, unreadOnly, top, ct).ConfigureAwait(false);
            if (messages.Count == 0)
            {
                return "No message matched.";
            }

            var builder = new StringBuilder();
            builder.AppendLine($"{messages.Count} message(s) in {accountSettings.Address}:");
            if (!string.IsNullOrWhiteSpace(search))
            {
                builder.AppendLine(
                    unreadOnly
                        ? "(ordered by relevance; unreadOnly was ignored because Microsoft Graph cannot combine $search with $filter)"
                        : "(ordered by relevance)");
            }

            foreach (var message in messages)
            {
                builder.AppendLine(
                    $"- id={message.Id} | {ToolFormatting.Timestamp(message.ReceivedDateTime)} | " +
                    $"from={ToolFormatting.Party(message.From)} | " +
                    $"{(message.IsRead == true ? "read" : "UNREAD")} | " +
                    $"subject={ToolFormatting.Clip(message.Subject, 120)}" +
                    (message.Importance is "high" or "low" ? $" | importance={message.Importance}" : string.Empty) +
                    (message.Categories is { Count: > 0 } ? $" | categories={string.Join(", ", message.Categories)}" : string.Empty));
            }

            return builder.ToString().TrimEnd();
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_read_message")]
    [Description("Reads one Outlook message including its full body text, recipients and metadata.")]
    private async Task<string> ReadMessage(
        [Description("The message id returned by outlook_list_messages.")] string messageId,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [Description("Maximum number of body characters to return (1-20000).")] int maxBodyChars = 4000,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            RequireId(messageId, "messageId", "outlook_list_messages");

            var (accountSettings, session) = Context.Resolve(account);
            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.MailRead);
            // The card must name the message the user is about to expose, so read its summary first.
            var preview = await TryReadMessageSummaryAsync(session, messageId, ct).ConfigureAwait(false);
            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Subject, preview?.Subject is { Length: > 0 } s ? ToolFormatting.Clip(s, 80) : null),
                Field(LocaleKey.Outlook_Field_From, ToolFormatting.Party(preview?.From)));
            await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailRead,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_ReadMessage.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var message = await Mail.GetMessageAsync(session, messageId, ct).ConfigureAwait(false);

            var builder = new StringBuilder();
            builder.AppendLine($"Account: {accountSettings.Address}");
            builder.AppendLine($"Id: {message.Id}");
            builder.AppendLine($"Subject: {message.Subject}");
            builder.AppendLine($"From: {ToolFormatting.Party(message.From)}");
            builder.AppendLine($"To: {ToolFormatting.Recipients(message.ToRecipients)}");
            if (message.CcRecipients is { Count: > 0 })
            {
                builder.AppendLine($"Cc: {ToolFormatting.Recipients(message.CcRecipients)}");
            }

            builder.AppendLine($"Received: {ToolFormatting.Timestamp(message.ReceivedDateTime)}");
            builder.AppendLine($"Read: {(message.IsRead == true ? "yes" : "no")}");
            if (!string.IsNullOrWhiteSpace(message.Importance))
            {
                builder.AppendLine($"Importance: {message.Importance}");
            }

            if (message.Categories is { Count: > 0 })
            {
                builder.AppendLine($"Categories: {string.Join(", ", message.Categories)}");
            }

            builder.AppendLine($"Attachments: {(message.HasAttachments == true ? "yes" : "no")}");
            if (!string.IsNullOrWhiteSpace(message.WebLink))
            {
                builder.AppendLine($"WebLink: {message.WebLink}");
            }

            builder.AppendLine("--- Body ---");
            builder.Append(ToolFormatting.Clip(ToolFormatting.PlainText(message.Body), Math.Clamp(maxBodyChars, 1, 20000)));
            return builder.ToString();
        }, cancellationToken).ConfigureAwait(false);
    }

    // ---------------------------------------------------------------- mail write

    [ChatFunction("outlook_send_mail")]
    [Description("Sends an Outlook message. Always confirm the recipients, subject and body with the user before calling this.")]
    private async Task<string> SendMail(
        [Description("Recipient email addresses. Multiple addresses are allowed.")] string[] to,
        [Description("Subject line.")] string subject,
        [Description("Message body. Plain text unless bodyIsHtml is true.")] string body,
        [Description("Optional CC email addresses.")] string[]? cc = null,
        [Description("Optional BCC email addresses.")] string[]? bcc = null,
        [Description("When true, body is interpreted as HTML.")] bool bodyIsHtml = false,
        [Description("Email address or account id of the sending account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            if (to.Length == 0)
            {
                throw new OutlookToolException("At least one recipient is required.");
            }

            var (accountSettings, session) = Context.Resolve(account);

            var message = new GraphMessage
            {
                Subject = subject,
                Body = new GraphItemBody { ContentType = bodyIsHtml ? "HTML" : "Text", Content = body },
                ToRecipients = to.Select(BuildRecipient).ToList()
            };

            if (cc is { Length: > 0 })
            {
                message.CcRecipients = cc.Select(BuildRecipient).ToList();
            }

            if (bcc is { Length: > 0 })
            {
                message.BccRecipients = bcc.Select(BuildRecipient).ToList();
            }

            var summary = string.Format(
                LocaleKey.Outlook_Summary_SendMail.I18N(),
                accountSettings.Address,
                string.Join(Separator, to),
                ToolFormatting.Clip(subject, 80));
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailSend,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_SendMail.I18N(), BuildSendPreview(accountSettings, message)),
                    ct)
                .ConfigureAwait(false);

            await Mail.SendAsync(session, message, ct).ConfigureAwait(false);
            return WithNote($"Message sent from {accountSettings.Address} to {string.Join(", ", to)}.", note);
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_create_draft")]
    [Description("Creates a draft Outlook message in the Drafts folder without sending it. Use this when the user wants to write or review a message before sending. Returns the draft message id.")]
    private async Task<string> CreateDraft(
        [Description("Recipient email addresses. Multiple addresses are allowed.")] string[] to,
        [Description("Subject line.")] string subject,
        [Description("Message body. Plain text unless bodyIsHtml is true.")] string body,
        [Description("Optional CC email addresses.")] string[]? cc = null,
        [Description("Optional BCC email addresses.")] string[]? bcc = null,
        [Description("When true, body is interpreted as HTML.")] bool bodyIsHtml = false,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            if (to.Length == 0)
            {
                throw new OutlookToolException("At least one recipient is required.");
            }

            var (accountSettings, session) = Context.Resolve(account);

            var message = new GraphMessage
            {
                Subject = subject,
                Body = new GraphItemBody { ContentType = bodyIsHtml ? "HTML" : "Text", Content = body },
                ToRecipients = to.Select(BuildRecipient).ToList()
            };

            if (cc is { Length: > 0 })
            {
                message.CcRecipients = cc.Select(BuildRecipient).ToList();
            }

            if (bcc is { Length: > 0 })
            {
                message.BccRecipients = bcc.Select(BuildRecipient).ToList();
            }

            var summary = string.Format(
                LocaleKey.Outlook_Summary_CreateDraft.I18N(),
                accountSettings.Address,
                string.Join(Separator, to),
                ToolFormatting.Clip(subject, 80));
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailWrite,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_CreateDraft.I18N(), BuildSendPreview(accountSettings, message)),
                    ct)
                .ConfigureAwait(false);

            var draft = await Mail.CreateDraftAsync(session, message, ct).ConfigureAwait(false);
            return WithNote(
                $"Draft created in {accountSettings.Address} with id {draft.Id}. It is in the Drafts folder and has not been sent.",
                note);
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_update_message")]
    [Description("Updates an Outlook message: mark it read/unread, replace its categories, or change its importance. Only the provided fields are changed.")]
    private async Task<string> UpdateMessage(
        [Description("The message id returned by outlook_list_messages.")] string messageId,
        [Description("Set the read state. Omit to leave it unchanged.")] bool? isRead = null,
        [Description("Replace the categories with this list. Omit to leave them unchanged.")] string[]? categories = null,
        [Description("One of low, normal or high. Omit to leave it unchanged.")] string? importance = null,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            if (isRead is null && categories is null && importance is null)
            {
                throw new OutlookToolException("Provide at least one of isRead, categories or importance.");
            }

            RequireId(messageId, "messageId", "outlook_list_messages");

            var (accountSettings, session) = Context.Resolve(account);

            var patch = new GraphMessage();
            var changes = new List<string>();

            if (isRead is { } read)
            {
                patch.IsRead = read;
                changes.Add(read
                    ? LocaleKey.Outlook_Change_MarkRead.I18N()
                    : LocaleKey.Outlook_Change_MarkUnread.I18N());
            }

            if (categories is not null)
            {
                patch.Categories = categories.ToList();
                changes.Add(string.Format(
                    LocaleKey.Outlook_Change_Categories.I18N(),
                    string.Join(Separator, categories)));
            }

            if (importance is not null)
            {
                var normalized = importance.Trim().ToLowerInvariant();
                if (normalized is not ("low" or "normal" or "high"))
                {
                    throw new OutlookToolException("importance must be one of low, normal, high.");
                }

                patch.Importance = normalized;
                changes.Add(string.Format(LocaleKey.Outlook_Change_Importance.I18N(), normalized));
            }

            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.MailWrite);
            var current = await TryReadMessageSummaryAsync(session, messageId, ct).ConfigureAwait(false);
            var summary = string.Format(
                LocaleKey.Outlook_Summary_UpdateMessage.I18N(),
                DescribeMessage(current, messageId, accountSettings.Address),
                string.Join(Separator, changes));
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailWrite,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_UpdateMessage.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            await Mail.UpdateAsync(session, messageId, patch, ct).ConfigureAwait(false);
            return WithNote($"Message {messageId} updated ({string.Join(", ", changes)}).", note);
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_delete_message")]
    [Description("Deletes an Outlook message by moving it to the Deleted Items folder. The message stays recoverable; it is never permanently removed.")]
    private async Task<string> DeleteMessage(
        [Description("The message id returned by outlook_list_messages.")] string messageId,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            RequireId(messageId, "messageId", "outlook_list_messages");

            var (accountSettings, session) = Context.Resolve(account);

            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.MailDelete);
            var current = await TryReadMessageSummaryAsync(session, messageId, ct).ConfigureAwait(false);
            var summary = string.Format(
                LocaleKey.Outlook_Summary_DeleteMessage.I18N(),
                DescribeMessage(current, messageId, accountSettings.Address));
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.MailDelete,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_DeleteMessage.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var folder = await Mail.GetDeletedItemsFolderAsync(session, ct).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(folder.Id))
            {
                throw new OutlookToolException("Could not resolve the Deleted Items folder of this mailbox.");
            }

            await Mail.MoveAsync(session, messageId, folder.Id, ct).ConfigureAwait(false);
            return WithNote($"Message {messageId} moved to Deleted Items.", note);
        }, cancellationToken).ConfigureAwait(false);
    }

    // ---------------------------------------------------------------- calendar

    [ChatFunction("outlook_list_events")]
    [Description("Lists Outlook calendar events in a time window. Defaults to the next 7 days when no window is given.")]
    private async Task<string> ListEvents(
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [Description("Window start as an ISO 8601 timestamp, for example 2026-12-07T00:00:00Z.")] string? start = null,
        [Description("Window end as an ISO 8601 timestamp.")] string? end = null,
        [Description("Maximum number of events to return (1-100).")] int top = 50,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            var (accountSettings, session) = Context.Resolve(account);

            var from = ToolFormatting.ParseOptionalDateTime(start, "start") ?? DateTimeOffset.UtcNow;
            var to = ToolFormatting.ParseOptionalDateTime(end, "end") ?? from.AddDays(7);
            if (to <= from)
            {
                throw new OutlookToolException("end must be later than start.");
            }

            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Time, $"{ToolFormatting.RenderLocal(from)} → {ToolFormatting.RenderLocal(to)}"));
            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.CalendarRead);
            await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.CalendarRead,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_ListEvents.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var events = await Calendar.ListEventsAsync(session, from, to, top, ct).ConfigureAwait(false);
            if (events.Count == 0)
            {
                return $"No event between {ToolFormatting.RenderLocal(from)} and {ToolFormatting.RenderLocal(to)}.";
            }

            var builder = new StringBuilder();
            builder.AppendLine(
                $"{events.Count} event(s) in {accountSettings.Address} between {ToolFormatting.RenderLocal(from)} and {ToolFormatting.RenderLocal(to)}:");
            foreach (var item in events)
            {
                builder.AppendLine(
                    $"- id={item.Id} | {ToolFormatting.DateTime(item.Start)} → {ToolFormatting.DateTime(item.End)} | " +
                    $"{(item.IsAllDay == true ? "all-day | " : string.Empty)}" +
                    $"subject={ToolFormatting.Clip(item.Subject, 100)}" +
                    (item.Location?.DisplayName is { Length: > 0 } location ? $" | location={location}" : string.Empty));
            }

            return builder.ToString().TrimEnd();
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_read_event")]
    [Description("Reads one Outlook calendar event including its description, attendees and recurrence.")]
    private async Task<string> ReadEvent(
        [Description("The event id returned by outlook_list_events.")] string eventId,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            RequireId(eventId, "eventId", "outlook_list_events");

            var (accountSettings, session) = Context.Resolve(account);
            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.CalendarRead);
            // The card must name the event the user is about to expose, so read its summary first.
            var preview = await TryReadEventSummaryAsync(session, eventId, ct).ConfigureAwait(false);
            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Subject, preview?.Subject is { Length: > 0 } s ? ToolFormatting.Clip(s, 80) : null),
                Field(LocaleKey.Outlook_Field_Time, FormatTimeRange(preview?.Start, preview?.End)));
            await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.CalendarRead,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_ReadEvent.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            var item = await Calendar.GetEventAsync(session, eventId, ct).ConfigureAwait(false);

            var builder = new StringBuilder();
            builder.AppendLine($"Account: {accountSettings.Address}");
            builder.AppendLine($"Id: {item.Id}");
            builder.AppendLine($"Subject: {item.Subject}");
            builder.AppendLine($"Start: {ToolFormatting.DateTime(item.Start)}");
            builder.AppendLine($"End: {ToolFormatting.DateTime(item.End)}");
            builder.AppendLine($"All day: {(item.IsAllDay == true ? "yes" : "no")}");
            builder.AppendLine(
                item.IsReminderOn == true
                    ? $"Reminder: {item.ReminderMinutesBeforeStart ?? 0} minute(s) before start"
                    : "Reminder: off");
            builder.AppendLine($"Location: {item.Location?.DisplayName}");
            builder.AppendLine($"Organizer: {ToolFormatting.Party(item.Organizer)}");

            if (item.Attendees is { Count: > 0 })
            {
                builder.AppendLine("Attendees:");
                foreach (var attendee in item.Attendees)
                {
                    builder.AppendLine($"  - {attendee.EmailAddress?.Address} ({attendee.Type}, {attendee.Status?.Response})");
                }
            }

            if (item.Recurrence is { } recurrence)
            {
                builder.AppendLine($"Recurrence: {recurrence.Pattern?.Type} every {recurrence.Pattern?.Interval ?? 1}, range {recurrence.Range?.Type} from {recurrence.Range?.StartDate}");
            }

            if (!string.IsNullOrWhiteSpace(item.WebLink))
            {
                builder.AppendLine($"WebLink: {item.WebLink}");
            }

            var body = ToolFormatting.PlainText(item.Body);
            if (!string.IsNullOrWhiteSpace(body))
            {
                builder.AppendLine("--- Body ---");
                builder.Append(ToolFormatting.Clip(body, 4000));
            }

            return builder.ToString();
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_create_event")]
    [Description("Creates an Outlook calendar event. Always confirm the time, attendees and subject with the user before calling this.")]
    private async Task<string> CreateEvent(
        [Description("Event title.")] string subject,
        [Description("Start as an ISO 8601 timestamp, for example 2026-12-07T09:00:00Z.")] string start,
        [Description("End as an ISO 8601 timestamp.")] string end,
        [Description("Optional location.")] string? location = null,
        [Description("Optional attendee email addresses.")] string[]? attendees = null,
        [Description("Optional plain-text description.")] string? body = null,
        [Description("When true, the event lasts the whole day.")] bool isAllDay = false,
        [Description("Minutes before the start at which Outlook shows a reminder, for example 15. Omit to use the mailbox default. 0 turns the reminder off.")] int? reminderMinutesBeforeStart = null,
        [Description("Time zone the start and end wall-clock times belong to, for example 'China Standard Time' or 'Asia/Shanghai'. Omit for UTC.")] string? timeZone = null,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            var zone = ToolFormatting.ResolveTimeZone(timeZone);
            var zoneInfo = ToolFormatting.ResolveZoneInfo(timeZone);
            var startAt = ToolFormatting.TryParseWallClock(start, zoneInfo, "start")
                          ?? throw new OutlookToolException(
                              $"Could not parse '{start}' for start. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
            var endAt = ToolFormatting.TryParseWallClock(end, zoneInfo, "end")
                        ?? throw new OutlookToolException(
                            $"Could not parse '{end}' for end. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
            if (endAt <= startAt)
            {
                throw new OutlookToolException("end must be later than start.");
            }

            if (reminderMinutesBeforeStart is { } reminder && (reminder < 0 || reminder > 42300))
            {
                throw new OutlookToolException("reminderMinutesBeforeStart must be between 0 and 42300.");
            }

            var (accountSettings, session) = Context.Resolve(account);

            var @event = new GraphEvent
            {
                Subject = subject,
                Start = new GraphDateTimeTimeZone { DateTime = startAt.ToString("yyyy-MM-ddTHH:mm:ss"), TimeZone = zone },
                End = new GraphDateTimeTimeZone { DateTime = endAt.ToString("yyyy-MM-ddTHH:mm:ss"), TimeZone = zone },
                IsAllDay = isAllDay
            };

            if (reminderMinutesBeforeStart is { } minutes)
            {
                @event.IsReminderOn = minutes > 0;
                @event.ReminderMinutesBeforeStart = minutes;
            }

            if (!string.IsNullOrWhiteSpace(location))
            {
                @event.Location = new GraphLocation { DisplayName = location };
            }

            if (!string.IsNullOrWhiteSpace(body))
            {
                @event.Body = new GraphItemBody { ContentType = "Text", Content = body };
            }

            if (attendees is { Length: > 0 })
            {
                @event.Attendees = attendees
                    .Select(a => new GraphAttendee { EmailAddress = new GraphEmailAddress { Address = a }, Type = "required" })
                    .ToList();
            }

            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Subject, ToolFormatting.Clip(subject, 80)),
                Field(LocaleKey.Outlook_Field_Time, FormatTimeRange(@event.Start, @event.End)),
                Field(LocaleKey.Outlook_Field_Location, location),
                Field(LocaleKey.Outlook_Field_Attendees, attendees is { Length: > 0 } ? string.Join(Separator, attendees) : null),
                Field(
                    LocaleKey.Outlook_Field_Reminder,
                    reminderMinutesBeforeStart is { } r
                        ? string.Format(LocaleKey.Outlook_Summary_CreateEventReminder.I18N(), r)
                        : null),
                Field(LocaleKey.Outlook_Field_Body, string.IsNullOrWhiteSpace(body) ? null : ToolFormatting.Clip(body, 200)));

            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.CalendarWrite,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_CreateEvent.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            try
            {
                var created = await Calendar.CreateEventAsync(session, @event, ct).ConfigureAwait(false);
                return WithNote($"Event created with id {created.Id}.", note);
            }
            catch (GraphException e) when (IsForbidden(e))
            {
                // Microsoft can reject the attendee notification yet still create the event, and the
                // error carries no id. Look the event up so the model is not told a create that
                // actually happened has failed, which would make it retry and duplicate the event.
                var found = await TryFindEventAsync(session, subject, start, ct).ConfigureAwait(false);
                if (found?.Id is not { Length: > 0 } id)
                {
                    throw;
                }

                return WithNote(
                    DescribeRejectedNotification(e, $"The event was created with id {id}, but"),
                    note);
            }
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_update_event")]
    [Description("Updates an Outlook calendar event. Only the provided fields are changed.")]
    private async Task<string> UpdateEvent(
        [Description("The event id returned by outlook_list_events.")] string eventId,
        [Description("New title. Omit to leave it unchanged.")] string? subject = null,
        [Description("New start as an ISO 8601 timestamp. Omit to leave it unchanged.")] string? start = null,
        [Description("New end as an ISO 8601 timestamp. Omit to leave it unchanged.")] string? end = null,
        [Description("New location. Omit to leave it unchanged.")] string? location = null,
        [Description("New plain-text description. Omit to leave it unchanged.")] string? body = null,
        [Description("New reminder lead time in minutes, for example 15. Omit to leave it unchanged. 0 turns the reminder off.")] int? reminderMinutesBeforeStart = null,
        [Description("Time zone the new start and end wall-clock times belong to, for example 'China Standard Time' or 'Asia/Shanghai'. Omit for UTC. Only needed together with start or end.")] string? timeZone = null,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            if (subject is null && start is null && end is null && location is null && body is null &&
                reminderMinutesBeforeStart is null)
            {
                throw new OutlookToolException("Provide at least one field to update.");
            }

            if (reminderMinutesBeforeStart is { } requestedReminder &&
                (requestedReminder < 0 || requestedReminder > 42300))
            {
                throw new OutlookToolException("reminderMinutesBeforeStart must be between 0 and 42300.");
            }

            RequireId(eventId, "eventId", "outlook_list_events");

            var (accountSettings, session) = Context.Resolve(account);

            var patch = new GraphEvent();
            // Each entry is one "label: value" line of the approval card, rendered one per line so the
            // reader can scan the change set instead of parsing a run-on sentence.
            var changes = new List<string>();
            // The model must always see what was actually written, so it keeps a parallel list that
            // is not affected by the card compaction setting.
            var reported = new List<string>();
            var zone = ToolFormatting.ResolveTimeZone(timeZone);
            var zoneInfo = ToolFormatting.ResolveZoneInfo(timeZone);

            if (subject is not null)
            {
                patch.Subject = subject;
                changes.Add(Field(LocaleKey.Outlook_Field_Subject, ToolFormatting.Clip(subject, 60)));
                reported.Add(Field(LocaleKey.Outlook_Field_Subject, ToolFormatting.Clip(subject, 60)));
            }

            if (start is not null)
            {
                var startAt = ToolFormatting.TryParseWallClock(start, zoneInfo, "start")
                              ?? throw new OutlookToolException(
                                  $"Could not parse '{start}' for start. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
                patch.Start = new GraphDateTimeTimeZone { DateTime = startAt.ToString("yyyy-MM-ddTHH:mm:ss"), TimeZone = zone };
                changes.Add(Field(
                    LocaleKey.Outlook_Field_Start,
                    startAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)));
                reported.Add(Field(
                    LocaleKey.Outlook_Field_Start,
                    startAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)));
            }

            if (end is not null)
            {
                var endAt = ToolFormatting.TryParseWallClock(end, zoneInfo, "end")
                            ?? throw new OutlookToolException(
                                $"Could not parse '{end}' for end. Use an ISO 8601 value such as 2026-12-07T09:00:00Z.");
                patch.End = new GraphDateTimeTimeZone { DateTime = endAt.ToString("yyyy-MM-ddTHH:mm:ss"), TimeZone = zone };
                changes.Add(Field(
                    LocaleKey.Outlook_Field_End,
                    endAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)));
                reported.Add(Field(
                    LocaleKey.Outlook_Field_End,
                    endAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)));
            }

            if (location is not null)
            {
                patch.Location = new GraphLocation { DisplayName = location };
                changes.Add(Field(LocaleKey.Outlook_Field_Location, ToolFormatting.Clip(location, 60)));
                reported.Add(Field(LocaleKey.Outlook_Field_Location, ToolFormatting.Clip(location, 60)));
            }

            if (body is not null)
            {
                patch.Body = new GraphItemBody { ContentType = "Text", Content = body };
                // Showing the real text is the default because it is what the user needs to decide.
                // The setting lets a user with long descriptions keep the card compact.
                var bodyText = Context.Manager.Settings.ShowFullBodyInApproval
                    ? ToolFormatting.Clip(body, 500)
                    : LocaleKey.Outlook_Change_BodyValue.I18N();
                changes.Add(Field(LocaleKey.Outlook_Field_Body, bodyText));
                // The setting only compacts the card. The model still needs the real text, otherwise
                // it cannot tell the user what the event description now says.
                reported.Add(Field(LocaleKey.Outlook_Field_Body, ToolFormatting.Clip(body, 500)));
            }

            if (reminderMinutesBeforeStart is { } minutes)
            {
                patch.IsReminderOn = minutes > 0;
                patch.ReminderMinutesBeforeStart = minutes;
                changes.Add(Field(LocaleKey.Outlook_Field_Reminder, minutes > 0
                    ? string.Format(LocaleKey.Outlook_Change_ReminderValue.I18N(), minutes)
                    : LocaleKey.Outlook_Change_ReminderOffValue.I18N()));
                reported.Add(Field(LocaleKey.Outlook_Field_Reminder, minutes > 0
                    ? string.Format(LocaleKey.Outlook_Change_ReminderValue.I18N(), minutes)
                    : LocaleKey.Outlook_Change_ReminderOffValue.I18N()));
            }

            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.CalendarWrite);
            var current = await TryReadEventSummaryAsync(session, eventId, ct).ConfigureAwait(false);
            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Subject, current?.Subject is { Length: > 0 } s ? ToolFormatting.Clip(s, 80) : null),
                Field(LocaleKey.Outlook_Field_Time, FormatTimeRange(current?.Start, current?.End)),
                // The heading carries a trailing colon and each change follows on its own indented line.
                changes.Count > 0 ? $"{LocaleKey.Outlook_Field_Changes.I18N()}:\n{string.Join("\n", changes.Select(c => "- " + c))}" : string.Empty);
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.CalendarWrite,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_UpdateEvent.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            try
            {
                await Calendar.UpdateEventAsync(session, eventId, patch, ct).ConfigureAwait(false);
                return WithNote($"Event {eventId} updated ({string.Join(", ", reported)}).", note);
            }
            catch (GraphException e) when (IsForbidden(e))
            {
                // The update usually lands, but mere existence proves nothing: compare the fields that
                // were actually requested. A genuine rejection leaves the old values in place and must
                // not be reported as success.
                // A body change cannot be checked against the summary read, which does not select it, so
                // that case re-reads the full event instead of quietly counting as applied.
                var after = patch.Body is null
                    ? await TryReadEventSummaryAsync(session, eventId, ct).ConfigureAwait(false)
                    : await TryReadEventAsync(session, eventId, ct).ConfigureAwait(false);
                var applied = after is not null && PatchApplied(after, subject, location, reminderMinutesBeforeStart, patch);
                if (!applied)
                {
                    throw;
                }

                return WithNote(
                    DescribeRejectedNotification(e, $"The event was updated ({string.Join(", ", reported)}), but"),
                    note);
            }
        }, cancellationToken).ConfigureAwait(false);
    }

    [ChatFunction("outlook_delete_event")]
    [Description("Deletes an Outlook calendar event. Attendees receive a cancellation notice.")]
    private async Task<string> DeleteEvent(
        [Description("The event id returned by outlook_list_events.")] string eventId,
        [Description("Email address or account id of the target account. Omit to use the default account.")] string? account = null,
        [FromChatServices] IChatPluginUserInterface? userInterface = null,
        CancellationToken cancellationToken = default)
    {
        return await RunAsync(async ct =>
        {
            RequireId(eventId, "eventId", "outlook_list_events");

            var (accountSettings, session) = Context.Resolve(account);

            Context.Gate.EnsureNotDenied(accountSettings, OutlookPermission.CalendarWrite);
            var current = await TryReadEventSummaryAsync(session, eventId, ct).ConfigureAwait(false);
            var summary = Detail(
                Field(LocaleKey.Outlook_Field_Account, accountSettings.Address),
                Field(LocaleKey.Outlook_Field_Subject, current?.Subject is { Length: > 0 } s ? ToolFormatting.Clip(s, 80) : null),
                Field(LocaleKey.Outlook_Field_Time, FormatTimeRange(current?.Start, current?.End)),
                Field(LocaleKey.Outlook_Field_Location, current?.Location?.DisplayName),
                Field(
                    LocaleKey.Outlook_Field_Attendees,
                    current?.Attendees is { Count: > 0 } list
                        ? string.Join(Separator, list.Select(a => a.EmailAddress?.Address).Where(a => !string.IsNullOrWhiteSpace(a)))
                        : null));
            var note = await Context.EnsureAllowedAsync(
                    accountSettings,
                    OutlookPermission.CalendarWrite,
                    summary,
                    ct2 => AskAsync(userInterface, ct2, LocaleKey.Outlook_Ask_DeleteEvent.I18N(), summary),
                    ct)
                .ConfigureAwait(false);

            try
            {
                await Calendar.DeleteEventAsync(session, eventId, ct).ConfigureAwait(false);
                return WithNote($"Event {eventId} deleted.", note);
            }
            catch (GraphException e) when (IsForbidden(e))
            {
                // A deletion that did not happen leaves the event readable, so this distinguishes
                // "cancelled the notice but deleted" from a genuine refusal.
                // Only a 404 proves the event is gone; any other read failure leaves the outcome
                // unknown and must not be reported as a successful deletion.
                var gone = await IsEventGoneAsync(session, eventId, ct).ConfigureAwait(false);
                if (gone != true)
                {
                    throw;
                }

                return WithNote(
                    DescribeRejectedNotification(e, "The event was deleted, but"),
                    note);
            }
        }, cancellationToken).ConfigureAwait(false);
    }

    // ---------------------------------------------------------------- helpers

    /// <summary>
    /// Tells whether Microsoft answered a calendar write with HTTP 403.
    /// </summary>
    /// <remarks>
    /// Such a 403 is frequently not a permission problem: Microsoft rejects the attendee notification
    /// of an event while still applying the write itself. Callers must therefore re-read the event
    /// and report what actually happened instead of surfacing a bare failure.
    /// </remarks>
    private static bool IsForbidden(GraphException e) => e.StatusCode == 403;

    /// <summary>
    /// Reports whether an event is gone, judged strictly by a 404 from Microsoft Graph.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> when Graph says the event does not exist, <see langword="false"/> when it
    /// was read successfully, and <see langword="null"/> when the check itself failed and the outcome
    /// is therefore unknown.
    /// </returns>
    /// <remarks>
    /// A deletion answered with 403 means Microsoft rejected the cancellation notice; whether the
    /// event was removed anyway can only be settled by a read. Treating a transient failure of that
    /// read as proof of deletion would tell the model an event is gone while it still exists.
    /// </remarks>
    private async Task<bool?> IsEventGoneAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken)
    {
        try
        {
            await Calendar.GetEventSummaryAsync(session, eventId, cancellationToken).ConfigureAwait(false);
            return false;
        }
        catch (GraphException e) when (e.StatusCode == 404)
        {
            return true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Checks whether a re-read event really carries the values an update asked for.
    /// </summary>
    /// <remarks>
    /// Used only to interpret a 403 from Microsoft: the write is applied before the attendee
    /// notification is rejected, so the stored fields prove whether the patch landed. Only fields the
    /// caller actually requested are compared; a mismatch in any of them means the change was refused
    /// and the caller must surface the failure instead of a success.
    /// </remarks>
    private static bool PatchApplied(
        GraphEvent after,
        string? subject,
        string? location,
        int? reminderMinutesBeforeStart,
        GraphEvent patch)
    {
        if (subject is not null && !string.Equals(after.Subject, subject, StringComparison.Ordinal))
        {
            return false;
        }

        if (location is not null &&
            !string.Equals(after.Location?.DisplayName ?? string.Empty, location, StringComparison.Ordinal))
        {
            return false;
        }

        if (reminderMinutesBeforeStart is { } minutes)
        {
            var expectedOn = minutes > 0;
            if (after.IsReminderOn != expectedOn)
            {
                return false;
            }

            if (expectedOn && after.ReminderMinutesBeforeStart != minutes)
            {
                return false;
            }
        }

        // Graph does not promise to echo a time back in the zone it was written in: a GET without a
        // "Prefer: outlook.timezone" header returns start/end in UTC. Comparing the text would then
        // treat a landed write as refused whenever the target zone is not UTC, so the two readings
        // are resolved to instants and compared as such.
        if (patch.Start is not null && !SameMoment(after.Start, patch.Start))
        {
            return false;
        }

        if (patch.End is not null && !SameMoment(after.End, patch.End))
        {
            return false;
        }

        // A body patch can only be judged against a read that actually selected the body. Returning
        // true without looking would report a rejected description as written, because every other
        // field of a body-only update is null and trivially matches.
        if (patch.Body?.Content is { } wantedBody)
        {
            // Graph may store the description as HTML even when it was sent as plain text, so both
            // sides are reduced to their text before comparing; otherwise a landed write reads as a
            // mismatch purely because of markup the user never typed.
            var actualBody = ToolFormatting.PlainText(after.Body);
            var expectedBody = ToolFormatting.PlainText(new GraphItemBody { Content = wantedBody, ContentType = "Text" });
            if (!string.Equals(actualBody, expectedBody, StringComparison.Ordinal))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Compares two Graph date/time pairs as absolute instants rather than as text.
    /// </summary>
    /// <remarks>
    /// Falls back to a textual, seconds precision comparison when either side cannot be resolved to
    /// an instant, so an unreadable zone degrades to the previous behaviour instead of reporting a
    /// mismatch that was never observed.
    /// </remarks>
    private static bool SameMoment(GraphDateTimeTimeZone? actual, GraphDateTimeTimeZone wanted)
    {
        if (actual?.DateTime is not { Length: > 0 } actualWallClock)
        {
            return false;
        }

        if (wanted.DateTime is not { Length: > 0 } wantedWallClock)
        {
            return false;
        }

        if (ToolFormatting.TryToInstant(actualWallClock, actual.TimeZone, out var actualInstant) &&
            ToolFormatting.TryToInstant(wantedWallClock, wanted.TimeZone, out var wantedInstant))
        {
            return actualInstant == wantedInstant;
        }

        // Seconds precision is enough: Graph drops them for some event types.
        return System.DateTime.TryParse(actualWallClock, CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var a)
               && System.DateTime.TryParse(wantedWallClock, CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var w)
               && a == w;
    }

    /// <summary>
    /// Rejects a missing item id before any request is sent.
    /// </summary>
    /// <remarks>
    /// Graph answers an empty id with an empty object rather than an error, which the read tools
    /// would render as a successful result with blank fields. The model would then believe it read a
    /// real item, so the id is validated up front instead.
    /// </remarks>
    private static string RequireId(string? id, string parameterName, string sourceTool)
    {
        if (string.IsNullOrWhiteSpace(id))
        {
            throw new OutlookToolException(
                $"{parameterName} is required. Call {sourceTool} to obtain a valid id.");
        }

        return id;
    }

    /// <summary>
    /// Looks up a just created event by its subject and time window.
    /// </summary>
    /// <remarks>
    /// A create that Microsoft answers with 403 carries no event id, so the only way to learn whether
    /// the event exists is to search for it. The window is centred on the requested start and padded by
    /// a day on each side, because the wall-clock reading of the request may have been meant as UTC or
    /// as local time and the event lands on whichever Graph chose. Anchoring on the request rather than
    /// on the current time matters, since the event is usually in the future. The subject has to match
    /// exactly and the newest match wins, so a repeated create resolves to the event this call produced
    /// rather than an older one with the same subject.
    /// </remarks>
    private async Task<GraphEvent?> TryFindEventAsync(
        OutlookAccountSession session,
        string subject,
        string start,
        CancellationToken cancellationToken)
    {
        try
        {
            var anchor = ToolFormatting.ParseDateTime(start, "start");
            var from = anchor.AddDays(-1);
            var to = anchor.AddDays(1);

            var events = await Calendar.ListEventsAsync(session, from, to, 50, cancellationToken).ConfigureAwait(false);
            return events
                .Where(e => string.Equals(e.Subject, subject, StringComparison.Ordinal))
                .OrderByDescending(e => e.Start?.DateTime, StringComparer.Ordinal)
                .FirstOrDefault();
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Explains a 403 that Microsoft returned for a calendar write, after re-reading the event to see
    /// whether the change landed.
    /// </summary>
    private static string DescribeRejectedNotification(GraphException error, string outcome) =>
        $"{outcome} Microsoft returned HTTP 403 while processing the attendee notification of this event, "
        + "so the attendees may not have been notified. This is a Microsoft side rejection and not a missing "
        + $"Graph permission: {error.Message}";

    /// <summary>
    /// Separator between list items inside user facing summaries. Localized because Chinese enumerates
    /// with a different mark than English.
    /// </summary>
    private static string Separator => LocaleKey.Outlook_Summary_Separator.I18N();

    /// <summary>
    /// Builds one "label: value" line of an approval card detail block.
    /// </summary>
    /// <remarks>
    /// The card header is a plain wrapping <c>TextBlock</c>, so the detail block is laid out with
    /// newlines rather than any markup. Blank values are dropped so the card never shows an empty row.
    /// </remarks>
    private static string Field(string labelKey, string? value) =>
        string.IsNullOrWhiteSpace(value) ? string.Empty : $"{labelKey.I18N()}: {value}";

    /// <summary>
    /// Joins non-empty lines of an approval card detail block.
    /// </summary>
    private static string Detail(params string[] lines) =>
        string.Join("\n", lines.Where(l => !string.IsNullOrWhiteSpace(l)));

    /// <summary>
    /// Renders the start and end of an event as one readable range in the system time zone.
    /// </summary>
    /// <remarks>
    /// The zone name is omitted because the reader is the user viewing their own calendar, and the
    /// repeated date is dropped when both ends fall on the same day. Times are always shown, so a
    /// multi-day event still reads unambiguously.
    /// </remarks>
    private static string? FormatTimeRange(GraphDateTimeTimeZone? start, GraphDateTimeTimeZone? end)
    {
        var from = ToolFormatting.LocalMoment(start);
        if (string.IsNullOrWhiteSpace(from)) return null;

        var to = ToolFormatting.LocalMoment(end);
        if (string.IsNullOrWhiteSpace(to)) return from;

        // "2026-12-10 10:00 → 11:00" when the event stays inside one day.
        var sameDay = from.Length >= 10 && to.Length >= 10 &&
                      string.Equals(from[..10], to[..10], StringComparison.Ordinal);
        return sameDay ? $"{from} → {to[11..]}" : $"{from} → {to}";
    }

    private static GraphRecipient BuildRecipient(string address) =>
        new() { EmailAddress = new GraphEmailAddress { Address = address.Trim() } };


    /// <summary>
    /// Keeps the tail of an opaque Graph id, which is what distinguishes events that share a prefix.
    /// </summary>
    private static string Shorten(string id) =>
        id.Length <= 12 ? id : "…" + id[^12..];

    /// <summary>
    /// Renders a message as readable text for an approval prompt: subject, sender and time first, with
    /// the opaque Graph id kept short at the end.
    /// </summary>
    private static string DescribeMessage(GraphMessage? message, string messageId, string address)
    {
        if (message?.Subject is not { Length: > 0 } subject)
        {
            return string.Format(LocaleKey.Outlook_Describe_Message_Fallback.I18N(), Shorten(messageId), address);
        }

        var from = ToolFormatting.Party(message.From);
        var when = ToolFormatting.Timestamp(message.ReceivedDateTime);
        var details = new List<string>();
        if (!string.IsNullOrWhiteSpace(from)) details.Add(string.Format(LocaleKey.Outlook_Describe_MessageFrom.I18N(), from));
        if (!string.IsNullOrWhiteSpace(when)) details.Add(when);

        var suffix = details.Count > 0
            ? string.Format(LocaleKey.Outlook_Describe_MessageDetails.I18N(), string.Join(Separator, details))
            : string.Empty;
        return string.Format(
            LocaleKey.Outlook_Describe_Message.I18N(),
            ToolFormatting.Clip(subject, 80),
            suffix,
            address,
            Shorten(messageId));
    }

    /// <summary>
    /// Reads an event for display purposes only. A failure here must never block the operation itself,
    /// so any error degrades to <see langword="null"/> and the caller falls back to the id.
    /// </summary>
    private async Task<GraphEvent?> TryReadEventSummaryAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken)
    {
        try
        {
            return await Calendar.GetEventSummaryAsync(session, eventId, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Reads an event including its body, for checks that the summary projection cannot answer.
    /// </summary>
    /// <remarks>
    /// Same failure policy as <see cref="TryReadEventSummaryAsync"/>: a read that breaks must not turn a
    /// write into an exception of its own, so the caller treats <see langword="null"/> as "not verifiable".
    /// </remarks>
    private async Task<GraphEvent?> TryReadEventAsync(
        OutlookAccountSession session,
        string eventId,
        CancellationToken cancellationToken)
    {
        try
        {
            return await Calendar.GetEventAsync(session, eventId, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Reads a message for display purposes only. A failure here must never block the operation itself.
    /// </summary>
    private async Task<GraphMessage?> TryReadMessageSummaryAsync(
        OutlookAccountSession session,
        string messageId,
        CancellationToken cancellationToken)
    {
        try
        {
            return await Mail.GetMessageSummaryAsync(session, messageId, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception)
        {
            return null;
        }
    }

    private static string BuildSendPreview(OutlookAccountSettings account, GraphMessage message)
    {
        var builder = new StringBuilder();
        builder.AppendLine($"{LocaleKey.Outlook_Preview_From.I18N()} {account.Address}");
        builder.AppendLine($"{LocaleKey.Outlook_Preview_To.I18N()} {ToolFormatting.Recipients(message.ToRecipients)}");
        if (message.CcRecipients is { Count: > 0 })
        {
            builder.AppendLine($"{LocaleKey.Outlook_Preview_Cc.I18N()} {ToolFormatting.Recipients(message.CcRecipients)}");
        }

        if (message.BccRecipients is { Count: > 0 })
        {
            builder.AppendLine($"{LocaleKey.Outlook_Preview_Bcc.I18N()} {ToolFormatting.Recipients(message.BccRecipients)}");
        }

        builder.AppendLine($"{LocaleKey.Outlook_Preview_Subject.I18N()} {message.Subject}");
        builder.AppendLine(LocaleKey.Outlook_Preview_Body.I18N());
        builder.Append(ToolFormatting.Clip(message.Body?.Content, 1500));
        return builder.ToString();
    }

    /// <summary>
    /// Asks the user through the chat UI. <see cref="IChatPluginUserInterface.AskQuestionAsync"/> is used
    /// on purpose: unlike <c>RequestConsentAsync</c> it is never short-circuited by the host approval mode,
    /// so the mod policy stays authoritative.
    /// </summary>
    /// <remarks>
    /// The approval card also exposes the host's optional free-text box. Whatever the user types there is
    /// returned as <see cref="PermissionAnswer.Note"/> so the tool result can carry it back to the model.
    /// The decision itself is read from the selected option only, so typing a note can never turn a
    /// refusal into an approval.
    /// <para>
    /// The host answers with the selected option's <c>Content</c> string, not with an option id. The
    /// comparison therefore uses the exact caption that was sent, resolved in the current language, so
    /// localizing the card cannot silently turn every approval into a refusal.
    /// </para>
    /// </remarks>
    private static async Task<PermissionAnswer> AskAsync(
        IChatPluginUserInterface? userInterface,
        CancellationToken cancellationToken,
        string question,
        string detail)
    {
        if (userInterface is null)
        {
            throw new OutlookToolException(
                "This operation requires the user's confirmation, but no chat interface is available (the tool may be running in the background). Ask the user to run it in the foreground.");
        }

        var allow = LocaleKey.Outlook_Ask_Allow.I18N();
        var deny = LocaleKey.Outlook_Ask_Deny.I18N();

        var answers = await userInterface.AskQuestionAsync(
                [
                    new ChatPluginQuestion
                    {
                        Id = "confirm",
                        Question = $"{question}\n\n{detail}",
                        MultiSelect = false,
                        Options =
                        [
                            new ChatPluginQuestionOption
                            {
                                Content = allow,
                                Description = LocaleKey.Outlook_Ask_AllowDescription.I18N()
                            },
                            new ChatPluginQuestionOption
                            {
                                Content = deny,
                                Description = LocaleKey.Outlook_Ask_DenyDescription.I18N()
                            }
                        ]
                    }
                ],
                cancellationToken)
            .ConfigureAwait(false);

        var answer = answers.FirstOrDefault();
        return new PermissionAnswer(
            answer?.Selected.Contains(allow, StringComparer.Ordinal) == true,
            answer?.FreeText);
    }

    /// <summary>
    /// Appends the user's supplementary note to a tool result so the model receives what the user typed
    /// in the approval card. Returns the result unchanged when the user left the box empty.
    /// </summary>
    private static string WithNote(string result, string? note) =>
        string.IsNullOrWhiteSpace(note) ? result : $"{result}\nUser's supplementary note: {note}";

    /// <summary>
    /// Runs a tool body and converts expected failures into a compact, model readable error string.
    /// </summary>
    private static async Task<string> RunAsync(Func<CancellationToken, Task<string>> body, CancellationToken cancellationToken)
    {
        try
        {
            return await body(cancellationToken).ConfigureAwait(false);
        }
        catch (OutlookOperationDeclinedException e)
        {
            return string.IsNullOrWhiteSpace(e.Note)
                ? $"Declined: {e.Message}"
                : $"Declined: {e.Message}\nUser's supplementary note: {e.Note}";
        }
        catch (OutlookPermissionDeniedException e)
        {
            return $"Denied by the user's Outlook permission settings: {e.Message}";
        }
        catch (OutlookToolException e)
        {
            return $"Error: {e.Message}";
        }
        catch (OutlookAuthenticationException e)
        {
            return $"Authentication error: {e.Message}";
        }
        catch (GraphException e)
        {
            return $"Microsoft Graph error: {e.Message}";
        }
        catch (JsonException e)
        {
            return $"Microsoft Graph returned a payload this mod could not read: {e.Message}";
        }
        // Cancellation must reach the host as cancellation. Returning a normal string would make an
        // aborted tool look like a successful result and could drive retry or re-prompt loops.
        catch (HttpRequestException e)
        {
            return $"Network error while contacting Microsoft Graph: {e.Message}";
        }
    }
}