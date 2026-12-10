using System.Collections.Concurrent;
using System.Diagnostics;
using Outlook.Authentication;
using Outlook.Configuration;
using Outlook.Graph;

namespace Outlook;

/// <summary>
/// Owns the account list, token sessions and the shared <see cref="HttpClient"/> instances.
/// This is the single source of truth used by both the settings UI and the AI tools.
/// </summary>
public sealed class OutlookAccountManager : IDisposable
{
    private readonly OutlookSettings _settings;
    private readonly TokenStore _tokenStore = new();
    private readonly OutlookAuthService _authService;
    private readonly GraphClient _graphClient;
    private readonly HttpClient _httpClient;
    private readonly ConcurrentDictionary<string, OutlookAccountSession> _sessions = new(StringComparer.OrdinalIgnoreCase);
    private readonly Lock _gate = new();
    private int _isDisposed;
    // >0 while this manager mutates settings under _gate. Settings raise AccountsChanged
    // synchronously inside such mutations, which would otherwise forward Changed to
    // subscribers while _gate is held; suppression lets us raise Changed once, outside.
    private int _suppressForward;

    public OutlookAccountManager(OutlookSettings settings)
    {
        _settings = settings;
        _httpClient = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(100)
        };
        _httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("EverywhereMod-Outlook/1.0");

        _authService = new OutlookAuthService(_httpClient);
        _graphClient = new GraphClient(_httpClient);

        _settings.AccountsChanged += OnSettingsAccountsChanged;
        Reconcile();
    }

    /// <summary>
    /// Raised whenever the effective account list changes.
    /// </summary>
    public event EventHandler? Changed;

    /// <summary>
    /// The persistent settings backing this manager.
    /// </summary>
    public OutlookSettings Settings => _settings;

    /// <summary>
    /// Whether the host secret store is usable.
    /// </summary>
    public bool SecretStoreAvailable => _tokenStore.IsAvailable;

    /// <summary>
    /// The Microsoft Graph client bound to the shared <see cref="HttpClient"/>.
    /// </summary>
    public GraphClient Graph => _graphClient;

    /// <summary>
    /// Drops sessions whose account disappeared and creates sessions for accounts that have a stored token.
    /// </summary>
    public void Reconcile()
    {
        lock (_gate)
        {
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                return;
            }

            // Snapshotted under the settings lock; never enumerate the live collection.
            var accounts = _settings.SnapshotAccounts();
            var known = accounts.Select(a => a.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);

            foreach (var id in _sessions.Keys.Where(id => !known.Contains(id)).ToArray())
            {
                if (_sessions.TryRemove(id, out var stale))
                {
                    stale.Dispose();
                }
            }

            foreach (var account in accounts)
            {
                if (_sessions.ContainsKey(account.Id))
                {
                    continue;
                }

                if (_tokenStore.TryGet(account.Id) is { } bundle && !string.IsNullOrEmpty(bundle.AccessToken))
                {
                    _sessions[account.Id] = new OutlookAccountSession(account.Id, bundle, _authService, _tokenStore);
                }
            }
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Returns the live session of an account, or <see langword="null"/> when it is not connected.
    /// </summary>
    public OutlookAccountSession? TryGetSession(string accountId) =>
        _sessions.TryGetValue(accountId, out var session) ? session : null;

    /// <summary>
    /// Runs the interactive sign-in flow and stores the resulting account.
    /// </summary>
    public async Task<OutlookAccountSettings> ConnectAsync(
        Func<string, CancellationToken, Task>? openBrowserAsync,
        CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(Volatile.Read(ref _isDisposed) != 0, this);

        if (!_tokenStore.IsAvailable)
        {
            throw new OutlookAuthenticationException(
                "The host secret store is unavailable, so tokens cannot be stored securely. Connect an account in the main Everywhere window.");
        }

        var connected = await _authService.ConnectAsync(openBrowserAsync ?? OpenBrowserAsync, cancellationToken).ConfigureAwait(false);

        OutlookAccountSettings account;
        lock (_gate)
        {
            // The interactive sign-in above may have run for minutes, during which
            // Dispose() may have completed. Re-check under the gate so a racing
            // dispose never lets us persist tokens or create a session afterwards.
            ObjectDisposedException.ThrowIf(Volatile.Read(ref _isDisposed) != 0, this);

            Interlocked.Increment(ref _suppressForward);
            try
            {
            _tokenStore.Set(connected.Id, connected.Tokens);

            account = _settings.FindAccount(connected.Id) ?? new OutlookAccountSettings();
            account.Id = connected.Id;
            account.Address = connected.Address;
            account.DisplayName = connected.DisplayName;
            account.TenantId = connected.Tokens.TenantId;

            if (_settings.FindAccount(connected.Id) is null)
            {
                account.ResetToDefaults();
                _settings.AddAccount(account);
            }

            if (_sessions.TryRemove(connected.Id, out var stale))
            {
                stale.Dispose();
            }

            _sessions[connected.Id] = new OutlookAccountSession(connected.Id, connected.Tokens, _authService, _tokenStore);
            _settings.Normalize();
            }
            finally
            {
                Interlocked.Decrement(ref _suppressForward);
            }
        }

        Changed?.Invoke(this, EventArgs.Empty);
        return account;
    }

    /// <summary>
    /// Removes an account and deletes its stored tokens.
    /// </summary>
    /// <exception cref="OutlookAuthenticationException">
    /// The account was removed but its stored tokens could not be confirmed deleted. The caller must not
    /// report a clean disconnect in that case, because a refresh token would still be readable in the
    /// secret store.
    /// </exception>
    public void Disconnect(string accountId)
    {
        bool tokensRemoved;

        lock (_gate)
        {
            // Same disposed check as ConnectAsync/Reconcile. Dispose() exchanges _isDisposed
            // before taking _gate, so inside the gate this is sufficient to stop deleting
            // tokens, mutating settings, or raising Changed after disposal.
            ObjectDisposedException.ThrowIf(Volatile.Read(ref _isDisposed) != 0, this);

            Interlocked.Increment(ref _suppressForward);
            try
            {
                if (_sessions.TryRemove(accountId, out var session))
                {
                    session.Dispose();
                }

                tokensRemoved = _tokenStore.Delete(accountId);

                var account = _settings.FindAccount(accountId);
                if (account is not null)
                {
                    _settings.RemoveAccount(account);
                }

                _settings.Normalize();
            }
            finally
            {
                Interlocked.Decrement(ref _suppressForward);
            }
        }

        Changed?.Invoke(this, EventArgs.Empty);

        // The account is already gone from the list, so this is reported after the change was published:
        // the caller needs to know the token may still exist rather than believe the disconnect was clean.
        if (!tokensRemoved)
        {
            throw new OutlookAuthenticationException(
                "The account was removed, but its stored token could not be deleted from the secret store. Remove the entry manually if the host offers a way to do so.");
        }
    }

    /// <summary>
    /// Marks an account as the one used when a tool call does not specify one.
    /// </summary>
    public void SetDefault(string accountId)
    {
        lock (_gate)
        {
            // Same disposed check as Disconnect/ConnectAsync: a disposed manager must not
            // mutate settings or raise Changed. Dispose() exchanges _isDisposed before
            // taking _gate, so checking here inside the gate is sufficient.
            ObjectDisposedException.ThrowIf(Volatile.Read(ref _isDisposed) != 0, this);

            if (_settings.FindAccount(accountId) is null)
            {
                return;
            }

            Interlocked.Increment(ref _suppressForward);
            try
            {
            _settings.DefaultAccountId = accountId;
            }
            finally
            {
                Interlocked.Decrement(ref _suppressForward);
            }
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Opens the authorization URL in the default browser.
    /// </summary>
    public static Task OpenBrowserAsync(string url, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true })?.Dispose();
        }
        catch (Exception e)
        {
            throw new OutlookAuthenticationException($"Could not open the browser automatically. Open this URL manually: {url}", e);
        }

        return Task.CompletedTask;
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        // Taken so a ConnectAsync/Reconcile that already passed its pre-await check
        // cannot persist tokens or create a session after we dispose the client.
        lock (_gate)
        {
        _settings.AccountsChanged -= OnSettingsAccountsChanged;

        foreach (var session in _sessions.Values)
        {
            session.Dispose();
        }

        _sessions.Clear();
        _httpClient.Dispose();
        }
    }

    private void OnSettingsAccountsChanged(object? sender, EventArgs e)
    {
        // Suppress forwarding while the manager itself mutates settings under _gate;
        // the mutating method raises Changed once, after releasing the gate.
        if (Volatile.Read(ref _suppressForward) != 0)
        {
            return;
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }
}