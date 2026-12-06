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

            var known = _settings.Accounts.Select(a => a.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);

            foreach (var id in _sessions.Keys.Where(id => !known.Contains(id)).ToArray())
            {
                if (_sessions.TryRemove(id, out var stale))
                {
                    stale.Dispose();
                }
            }

            foreach (var account in _settings.Accounts)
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
            _tokenStore.Set(connected.Id, connected.Tokens);

            account = _settings.FindAccount(connected.Id) ?? new OutlookAccountSettings();
            account.Id = connected.Id;
            account.Address = connected.Address;
            account.DisplayName = connected.DisplayName;
            account.TenantId = connected.Tokens.TenantId;

            if (_settings.FindAccount(connected.Id) is null)
            {
                account.ResetToDefaults();
                _settings.Accounts.Add(account);
            }

            if (_sessions.TryRemove(connected.Id, out var stale))
            {
                stale.Dispose();
            }

            _sessions[connected.Id] = new OutlookAccountSession(connected.Id, connected.Tokens, _authService, _tokenStore);
            _settings.Normalize();
        }

        Changed?.Invoke(this, EventArgs.Empty);
        return account;
    }

    /// <summary>
    /// Removes an account and deletes its stored tokens.
    /// </summary>
    public void Disconnect(string accountId)
    {
        lock (_gate)
        {
            if (_sessions.TryRemove(accountId, out var session))
            {
                session.Dispose();
            }

            _tokenStore.Delete(accountId);

            var account = _settings.FindAccount(accountId);
            if (account is not null)
            {
                _settings.Accounts.Remove(account);
            }

            _settings.Normalize();
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Marks an account as the one used when a tool call does not specify one.
    /// </summary>
    public void SetDefault(string accountId)
    {
        lock (_gate)
        {
            if (_settings.FindAccount(accountId) is null)
            {
                return;
            }

            _settings.DefaultAccountId = accountId;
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

        _settings.AccountsChanged -= OnSettingsAccountsChanged;

        foreach (var session in _sessions.Values)
        {
            session.Dispose();
        }

        _sessions.Clear();
        _httpClient.Dispose();
    }

    private void OnSettingsAccountsChanged(object? sender, EventArgs e) => Changed?.Invoke(this, EventArgs.Empty);
}