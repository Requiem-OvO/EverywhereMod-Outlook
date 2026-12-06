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
/// Raised when the user declines an operation in the chat window.
/// </summary>
public sealed class OutlookOperationDeclinedException(string reason) : Exception(reason);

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
    public async Task EnsureAllowedAsync(
        OutlookAccountSettings account,
        OutlookPermission permission,
        string summary,
        Func<CancellationToken, Task<bool>> ask,
        CancellationToken cancellationToken)
    {
        switch (account.GetLevel(permission))
        {
            case PermissionLevel.AlwaysAllow:
                return;

            case PermissionLevel.AlwaysDeny:
                throw new OutlookPermissionDeniedException(permission, summary);

            case PermissionLevel.Ask:
            default:
                if (!await ask(cancellationToken).ConfigureAwait(false))
                {
                    throw new OutlookOperationDeclinedException($"The user declined the '{permission}' operation: {summary}");
                }

                return;
        }
    }
}