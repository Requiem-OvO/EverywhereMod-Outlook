namespace Outlook.Graph;

/// <summary>
/// Raised when Microsoft Graph returns an error response.
/// </summary>
public sealed class GraphException : Exception
{
    public GraphException(string message, int statusCode, string? code = null)
        : base(message)
    {
        StatusCode = statusCode;
        Code = code;
    }

    /// <summary>HTTP status code returned by Microsoft Graph.</summary>
    public int StatusCode { get; }

    /// <summary>Microsoft Graph error code, for example <c>ErrorAccessDenied</c>.</summary>
    public string? Code { get; }
}