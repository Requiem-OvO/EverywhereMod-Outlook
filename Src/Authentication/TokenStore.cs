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
        LegacyServiceName
    ];

    /// <summary>
    /// Legacy service name that older builds wrote token bundles under. A migrated account must not
    /// keep a stale copy there: its refresh token was already rotated by the primary path, so leaving
    /// the old entry behind keeps a revoked credential readable as long as the store holds it, and a
    /// later fallback read would hand out a credential the server has invalidated. Kept as a single
    /// shared constant so the write path and the read path cannot drift apart on the suffix.
    /// </summary>
    private const string LegacyServiceName = OutlookAuthOptions.SecretServiceName + ".tokens";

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
    /// <remarks>
    /// A missing entry is signalled by an empty secret, so an exception from the store means a real failure
    /// (a locked keychain, an unavailable D-Bus, a permission error) rather than "no token". Only the store
    /// being unavailable is treated as "nothing to read"; every other failure propagates, because silently
    /// returning null made a broken store look exactly like a disconnected account.
    /// </remarks>
    public TokenBundle? TryGet(string accountId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(accountId);

        foreach (var service in FallbackServiceNames)
        {
            string? secret;
            try
            {
                secret = NativeSecretStore.Instance.GetSecret(service, accountId);
            }
            catch (InvalidOperationException)
            {
                // Same condition IsAvailable reports; the entry cannot be read in this process at all.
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
                // A present but corrupted entry must not fall through to the legacy service: that bundle's
                // refresh token may already have been rotated or revoked by the primary path, so returning
                // it would hand out a credential the server has invalidated. The account is reported as
                // needing reconnection instead.
                return null;
            }
        }

        return null;
    }

    /// <summary>
    /// Writes the token bundle of an account.
    /// </summary>
    /// <remarks>
    /// The legacy entry is deleted first and its failure is not swallowed. The host stores tolerate a
    /// missing entry (Windows: ERROR_NOT_FOUND, macOS: ItemNotFound, Linux: no matching entry), so a
    /// failed delete means a real failure such as a locked keychain: the revoked old refresh token
    /// would otherwise stay readable while Set reported success. Deleting before writing also closes
    /// the window in which both copies exist, and never leaves a "primary written but reported as
    /// failed" state. Callers treat a throw as a persistence failure: a refresh surfaces it as an
    /// <see cref="OutlookAuthenticationException"/> and a fresh connect fails with an error, which is
    /// the correct outcome while the revoked legacy credential is still readable.
    /// </remarks>
    public void Set(string accountId, TokenBundle bundle)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(accountId);

        // Delete the legacy copy first so a failure aborts before the primary entry is written and
        // two copies never coexist.
        NativeSecretStore.Instance.DeleteSecret(LegacyServiceName, accountId);

        var json = JsonSerializer.Serialize(bundle, TokenBundleJsonContext.Default.TokenBundle);
        NativeSecretStore.Instance.SetSecret(OutlookAuthOptions.SecretServiceName, accountId, json);
    }

    /// <summary>
    /// Removes every stored token bundle of an account.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> when every service name was cleaned without error. A caller that reports the
    /// account as removed while this returns <see langword="false"/> would leave a refresh token readable
    /// in the secret store.
    /// </returns>
    public bool Delete(string accountId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(accountId);

        var clean = true;
        foreach (var service in FallbackServiceNames)
        {
            try
            {
                NativeSecretStore.Instance.DeleteSecret(service, accountId);
            }
            catch (Exception)
            {
                // Either nothing was stored under this service name, or the store refused the removal.
                // The two cannot be told apart through the native API, so the caller is told the cleanup
                // was not confirmed rather than being led to believe the token is gone.
                clean = false;
            }
        }

        return clean;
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