namespace Outlook.Authentication;

/// <summary>
/// Raised when an OAuth flow fails or an account can no longer be refreshed.
/// </summary>
public sealed class OutlookAuthenticationException : Exception
{
    public OutlookAuthenticationException(string message)
        : base(message)
    {
    }

    public OutlookAuthenticationException(string message, string? detail)
        : base(string.IsNullOrWhiteSpace(detail) ? message : $"{message}: {detail}")
    {
        Detail = detail;
    }

    public OutlookAuthenticationException(string message, Exception innerException)
        : base(message, innerException)
    {
    }

    /// <summary>
    /// Additional detail reported by the identity provider, when available.
    /// </summary>
    public string? Detail { get; }
}