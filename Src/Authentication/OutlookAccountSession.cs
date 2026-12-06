namespace Outlook.Authentication;

/// <summary>
/// A live token handle for one account. Refreshes are serialized per account so concurrent tool calls
/// do not race against the same refresh token.
/// </summary>
public sealed class OutlookAccountSession
{
    private static readonly TimeSpan RefreshSkew = TimeSpan.FromMinutes(5);

    private readonly OutlookAuthService _authService;
    private readonly TokenStore _tokenStore;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private TokenBundle _bundle;
    private int _isDisposed;

    public OutlookAccountSession(string accountId, TokenBundle bundle, OutlookAuthService authService, TokenStore tokenStore)
    {
        AccountId = accountId;
        _bundle = bundle;
        _authService = authService;
        _tokenStore = tokenStore;
    }

    /// <summary>
    /// Identifier of the account this session belongs to.
    /// </summary>
    public string AccountId { get; }

    /// <summary>
    /// Returns a usable access token, refreshing it when it is close to expiry.
    /// </summary>
    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(Volatile.Read(ref _isDisposed) != 0, this);

        if (!_bundle.NeedsRefresh(RefreshSkew))
        {
            return _bundle.AccessToken;
        }

        if (!await TryRefreshAsync(cancellationToken).ConfigureAwait(false))
        {
            throw new OutlookAuthenticationException("The account token could not be refreshed. Disconnect and connect the account again.");
        }

        return _bundle.AccessToken;
    }

    /// <summary>
    /// Forces a token refresh. Returns <see langword="false"/> when the refresh is impossible.
    /// </summary>
    public async Task<bool> TryRefreshAsync(CancellationToken cancellationToken)
    {
        if (Volatile.Read(ref _isDisposed) != 0)
        {
            return false;
        }

        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(_bundle.RefreshToken))
            {
                return false;
            }

            var refreshed = await _authService.RefreshAsync(_bundle, cancellationToken).ConfigureAwait(false);
            _bundle = refreshed;
            _tokenStore.Set(AccountId, refreshed);
            return true;
        }
        catch (OutlookAuthenticationException)
        {
            return false;
        }
        finally
        {
            _gate.Release();
        }
    }

    /// <summary>
    /// Returns the current bundle without refreshing. Used by diagnostics only.
    /// </summary>
    public TokenBundle Peek() => _bundle;

    /// <summary>
    /// Releases the session. The stored token bundle in the secret store is left untouched.
    /// </summary>
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        _gate.Dispose();
    }
}