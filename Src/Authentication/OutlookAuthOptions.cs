namespace Outlook.Authentication;

/// <summary>
/// Static Microsoft Entra ID / Microsoft Graph OAuth configuration of the mod.
/// </summary>
public static class OutlookAuthOptions
{
    /// <summary>
    /// Application (client) id of the Entra app registration.
    /// </summary>
    public const string ClientId = "9d91d346-bcaa-4dc7-a087-89696adc791e";

    /// <summary>
    /// Authority tenant segment. <c>common</c> allows both work/school and personal Microsoft accounts.
    /// </summary>
    public const string Tenant = "common";

    /// <summary>
    /// Delegated Microsoft Graph permissions requested at sign-in.
    /// </summary>
    public const string Scopes =
        "offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read";

    /// <summary>
    /// Authorization endpoint of the v2.0 endpoint.
    /// </summary>
    public static string AuthorizationEndpoint => $"https://login.microsoftonline.com/{Tenant}/oauth2/v2.0/authorize";

    /// <summary>
    /// Token endpoint of the v2.0 endpoint.
    /// </summary>
    public static string TokenEndpoint => $"https://login.microsoftonline.com/{Tenant}/oauth2/v2.0/token";

    /// <summary>
    /// Microsoft Graph base URL.
    /// </summary>
    public const string GraphBaseUrl = "https://graph.microsoft.com/v1.0";

    /// <summary>
    /// Service name used as the key namespace of the host secret store.
    /// </summary>
    public const string SecretServiceName = "io.github.requiem-ovo.outlook";
}