using Outlook.Configuration;

namespace Outlook.Tools;

/// <summary>
/// Raised when the configured policy refuses an operation.
/// </summary>
public sealed class OutlookPermissionDeniedException(OutlookPermission permission, string reason)
    : Exception($"The '{permission}' permission is set to Always deny: {reason}")
{
    /// <summary>The permission that was refused.</summary>
    public OutlookPermission Permission { get; } = permission;
}

/// <summary>
/// Raised when the user declines an operation in the chat window. The optional note is the
/// supplementary text the user typed into the approval card; it is forwarded to the model so the
/// assistant can react to the user's instructions, but it never changes the decision itself.
/// </summary>
public sealed class OutlookOperationDeclinedException(string reason, string? note = null) : Exception(reason)
{
    /// <summary>Supplementary text typed into the approval card, or <see langword="null"/> when the user left it empty.</summary>
    public string? Note { get; } = note;
}

/// <summary>
/// The outcome of an interactive approval prompt.
/// </summary>
/// <param name="Allowed">
/// Whether the user approved the operation. Derived exclusively from the selected option, so the
/// free-text box can never turn a refusal into an approval.
/// </param>
/// <param name="Note">Supplementary text typed into the free-text box. Never influences <paramref name="Allowed"/>.</param>
public readonly record struct PermissionAnswer(bool Allowed, string? Note)
{
    /// <summary>An answer used when no prompt is shown.</summary>
    public static PermissionAnswer Approved => new(true, null);
}

/// <summary>
/// Applies the per-account three-state policy before any Microsoft Graph mutation or read.
/// This gate is authoritative: it is evaluated inside the tool and is therefore not affected by
/// the host tool approval mode, including Full Access.
/// </summary>
public sealed class PermissionGate
{
    /// <summary>
    /// Evaluates the policy of a permission for one account.
    /// </summary>
    /// <param name="account">The account the operation targets.</param>
    /// <param name="permission">The capability being exercised.</param>
    /// <param name="summary">A short, user readable description of the pending operation.</param>
    /// <param name="ask">Invoked only when the policy is <see cref="PermissionLevel.Ask"/>.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    /// <returns>
    /// The supplementary note the user typed while approving, or <see langword="null"/> when the
    /// policy did not prompt or the user left the box empty. Tools append it to their result so the
    /// model sees what the user wrote.
    /// </returns>
    /// <summary>
    /// Refuses a permission that is set to <see cref="PermissionLevel.AlwaysDeny"/> before the caller
    /// fetches anything to describe the operation.
    /// </summary>
    /// <remarks>
    /// Several tools read a message or event summary so the approval card can name the item. That read
    /// must not happen when the user denied the permission outright, otherwise the refusal message
    /// would hand the subject and sender to the model even though the user refused to expose them.
    /// Call this before any such read; <see cref="EnsureAllowedAsync"/> still performs the full check.
    /// </remarks>
    public void EnsureNotDenied(OutlookAccountSettings account, OutlookPermission permission)
    {
        if (account.GetLevel(permission) == PermissionLevel.AlwaysDeny)
        {
            throw new OutlookPermissionDeniedException(permission, $"account {account.Address}");
        }
    }

    public async Task<string?> EnsureAllowedAsync(
        OutlookAccountSettings account,
        OutlookPermission permission,
        string summary,
        Func<CancellationToken, Task<PermissionAnswer>> ask,
        CancellationToken cancellationToken)
    {
        switch (account.GetLevel(permission))
        {
            case PermissionLevel.AlwaysAllow:
                return null;

            case PermissionLevel.AlwaysDeny:
                // Never include the summary here: it names mail or event content the user refused.
                throw new OutlookPermissionDeniedException(permission, $"account {account.Address}");

            case PermissionLevel.Ask:
            default:
                var answer = await ask(cancellationToken).ConfigureAwait(false);
                var note = NormalizeNote(answer.Note);
                if (!answer.Allowed)
                {
                    // The summary names the mail or event, so echoing it back would hand the model the
                    // content the user just refused to expose. Report the permission only.
                    throw new OutlookOperationDeclinedException(
                        $"The user declined the '{permission}' operation.",
                        note);
                }

                return note;
        }
    }

    /// <summary>
    /// Trims the user's note and caps its length so a single approval cannot flood the model context.
    /// CR/LF and other control characters are flattened to spaces because the note is appended to a
    /// tool result on its own line ("User's supplementary note: …"), where a newline would forge an
    /// extra result line the user never intended as a separate instruction.
    /// </summary>
    private static string? NormalizeNote(string? note)
    {
        if (string.IsNullOrWhiteSpace(note))
        {
            return null;
        }

        var trimmed = ToolFormatting.Sanitize(note.Trim());
        return trimmed.Length <= 500 ? trimmed : trimmed[..500] + "…";
    }
}