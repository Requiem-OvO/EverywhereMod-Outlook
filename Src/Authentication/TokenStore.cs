using System.Text.Json;
using Everywhere.Interop;

namespace Outlook.Authentication;

/// <summary>
/// Persists <see cref="TokenBundle"/> instances in the host secret store (Windows Credential Manager,
/// macOS Keychain, libsecret on Linux). Tokens never touch the settings file.
/// </summary>
public sealed class TokenStore
{
    private static readonly string[] FallbackServiceNames =
    [
        OutlookAuthOptions.SecretServiceName,
        OutlookAuthOptions.SecretServiceName + ".tokens"
    ];

    /// <summary>
    /// Returns whether the host secret store is usable in this process.
    /// </summary>
    public bool IsAvailable
    {
        get
        {
            try
            {
                _ = NativeSecretStore.Instance;
                return true;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }
    }

    /// <summary>
    /// Reads the token bundle of an account, or <see langword="null"/> when it does not exist or cannot be parsed.
    /// </summary>
    public TokenBundle? TryGet(string accountId)
    {
        foreach (var service in FallbackServiceNames)
        {
            string? secret;
            try
            {
                secret = NativeSecretStore.Instance.GetSecret(service, accountId);
            }
            catch (Exception)
            {
                continue;
            }

            if (string.IsNullOrWhiteSpace(secret))
            {
                continue;
            }

            try
            {
                return JsonSerializer.Deserialize(secret, TokenBundleJsonContext.Default.TokenBundle);
            }
            catch (JsonException)
            {
                // Ignore a corrupted entry; the account is reported as needing reconnection.
            }
        }

        return null;
    }

    /// <summary>
    /// Writes the token bundle of an account.
    /// </summary>
    public void Set(string accountId, TokenBundle bundle)
    {
        var json = JsonSerializer.Serialize(bundle, TokenBundleJsonContext.Default.TokenBundle);
        NativeSecretStore.Instance.SetSecret(OutlookAuthOptions.SecretServiceName, accountId, json);
    }

    /// <summary>
    /// Removes every stored token bundle of an account.
    /// </summary>
    public void Delete(string accountId)
    {
        foreach (var service in FallbackServiceNames)
        {
            try
            {
                NativeSecretStore.Instance.DeleteSecret(service, accountId);
            }
            catch (Exception)
            {
                // Nothing to delete for this service name.
            }
        }
    }

    /// <summary>
    /// Enumerates account identifiers currently holding a token bundle.
    /// </summary>
    public IReadOnlyList<string> EnumerateAccountIds()
    {
        try
        {
            return NativeSecretStore.Instance.EnumerateAccounts(OutlookAuthOptions.SecretServiceName);
        }
        catch (Exception)
        {
            return [];
        }
    }
}