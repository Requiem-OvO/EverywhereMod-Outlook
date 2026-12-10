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
        ThrowIfDisposed();

        if (!_bundle.NeedsRefresh(RefreshSkew))
        {
            return _bundle.AccessToken;
        }

        // Not forced: several tool calls can observe the same expiring token at once, and only the first
        // one to reach the gate actually needs to hit the token endpoint.
        if (!await TryRefreshAsync(cancellationToken, force: false).ConfigureAwait(false))
        {
            throw new OutlookAuthenticationException("The account token could not be refreshed. Disconnect and connect the account again.");
        }

        return _bundle.AccessToken;
    }

    /// <summary>
    /// Refreshes the token. Returns <see langword="false"/> when the refresh is impossible.
    /// </summary>
    /// <exception cref="OutlookAuthenticationException">
    /// The token endpoint returned a new bundle but it could not be persisted. This is not folded into
    /// <see langword="false"/>: the old refresh token is already invalidated server-side, so the caller
    /// needs the real diagnostic rather than a generic "refresh failed".
    /// </exception>
    /// <param name="force">
    /// When <see langword="false"/>, the refresh is skipped if another caller already produced a token that
    /// is no longer close to expiry. The 401 retry path passes <see langword="true"/> because the server
    /// rejected the current token, so a token another caller just fetched may still be the one to replace.
    /// </param>
    public async Task<bool> TryRefreshAsync(CancellationToken cancellationToken, bool force = true)
    {
        if (Volatile.Read(ref _isDisposed) != 0)
        {
            return false;
        }

        try
        {
            await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (ObjectDisposedException)
        {
            // The session was released while this caller waited. Report "not available" instead of letting
            // an exception type the callers do not handle escape.
            return false;
        }

        try
        {
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                return false;
            }

            // Double checked: the token may have been refreshed by whichever caller held the gate before
            // this one, in which case rotating the refresh token again would only burn token endpoint
            // calls and risk throttling the callers queued behind this one.
            if (!force && !_bundle.NeedsRefresh(RefreshSkew))
            {
                return true;
            }

            if (string.IsNullOrWhiteSpace(_bundle.RefreshToken))
            {
                return false;
            }

            // Only the token-endpoint failures are reported as "refresh is impossible". A persistence
            // failure below must escape as an OutlookAuthenticationException instead of being folded into
            // the same false answer, because the server has already rotated (invalidated) the refresh
            // token we still hold in memory: swallowing that failure here hid the real cause and made
            // every later refresh fail with invalid_grant while callers only saw a generic failure.
            TokenBundle refreshed;
            try
            {
                refreshed = await _authService.RefreshAsync(_bundle, cancellationToken).ConfigureAwait(false);
            }
            catch (OutlookAuthenticationException)
            {
                return false;
            }

            // The session may have been released while the refresh was in flight. Persisting the rotated
            // bundle now would write the token of an account the user just disconnected back into the
            // secret store, so the refresh is dropped instead.
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                return false;
            }

            // Persist before publishing in memory. The server has already invalidated the previous refresh
            // token, so keeping the rotated one only in memory would leave the account usable until the next
            // restart and permanently unrefreshable afterwards.
            try
            {
                _tokenStore.Set(AccountId, refreshed);
            }
            catch (Exception e) when (e is not OperationCanceledException)
            {
                throw new OutlookAuthenticationException(
                    "The refreshed token could not be stored, so the account may need to be reconnected.", e);
            }

            // Re-check after Set, not just before it. Disconnect disposes the session (which only sets
            // _isDisposed and does not take this gate) and then deletes the stored token, so the earlier
            // check and the Set are not atomic: a refresh that passed the earlier check can still be
            // overtaken by that Delete and then write the rotated bundle back. The post-Set re-check
            // covers every interleaving. If it observes the session as not disposed, Dispose necessarily
            // happens after the re-check and therefore its Delete also happens after our Set, so nothing
            // is resurrected. If it observes the session as disposed, we compensate with a Delete of our
            // own. That compensation is idempotent (Delete on a missing entry is a no-op in the host
            // stores), so racing it against Disconnect's own Delete is safe.
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                _tokenStore.Delete(AccountId);
                return false;
            }

            _bundle = refreshed;
            return true;
        }
        finally
        {
            try
            {
                _gate.Release();
            }
            catch (ObjectDisposedException)
            {
                // The semaphore is never disposed while callers may still be waiting on it, so this only
                // guards against a future change; releasing twice is not possible from this path.
            }
        }
    }

    /// <summary>
    /// Returns the current bundle without refreshing. Used by diagnostics only.
    /// </summary>
    /// <remarks>
    /// A copy is returned so a caller cannot mutate the live bundle, or serialize its secrets, without
    /// holding <see cref="_gate"/>.
    /// </remarks>
    public TokenBundle Peek() => new()
    {
        AccessToken = _bundle.AccessToken,
        RefreshToken = _bundle.RefreshToken,
        ExpiresAt = _bundle.ExpiresAt,
        Scope = _bundle.Scope,
        TenantId = _bundle.TenantId
    };

    /// <summary>
    /// Releases the session. The stored token bundle in the secret store is left untouched.
    /// </summary>
    /// <remarks>
    /// The semaphore is deliberately not disposed: a refresh may still be waiting on it or holding it, and
    /// disposing it would turn those callers into <see cref="ObjectDisposedException"/> instead of a clean
    /// "no longer available" answer. A <see cref="SemaphoreSlim"/> without waiters holds no unmanaged
    /// resource, so the garbage collector reclaims it.
    /// </remarks>
    public void Dispose()
    {
        Interlocked.Exchange(ref _isDisposed, 1);
    }

    private void ThrowIfDisposed()
    {
        if (Volatile.Read(ref _isDisposed) != 0)
        {
            // OutlookAuthenticationException rather than ObjectDisposedException, because the tool layer
            // converts this one into a message the model can act on.
            throw new OutlookAuthenticationException(
                "The Outlook account session was released. Ask the user to reconnect the account in the Outlook mod settings.");
        }
    }
}