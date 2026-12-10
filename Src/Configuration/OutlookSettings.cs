using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Text.Json.Serialization;
using CommunityToolkit.Mvvm.ComponentModel;
using Everywhere.Utilities;

namespace Outlook.Configuration;

/// <summary>
/// Persistent settings of the Outlook mod, stored by the host settings engine in the mod data directory.
/// Secrets are never stored here; only non-sensitive account metadata and permission policies.
/// </summary>
public sealed class OutlookSettings : ObservableObject
{
    /// <summary>
    /// Connected accounts. Read-only so the instance identity (and the
    /// <see cref="CollectionChanged"/> subscription in the constructor) stays
    /// fixed for the object's lifetime. <see cref="JsonObjectCreationHandlingAttribute"/>
    /// is required: with the default replace semantics the serializer skips a
    /// property that has no setter, so every account would silently vanish on
    /// load. Mutate through <see cref="AddAccount"/>/<see cref="RemoveAccount"/>
    /// so the change is performed under <c>_sync</c> and
    /// <see cref="AccountsChanged"/> is raised outside the lock.
    /// </summary>
    [JsonObjectCreationHandling(JsonObjectCreationHandling.Populate)]
    public ObservableCollection<OutlookAccountSettings> Accounts { get; } = [];

    // Guards every read/write of Accounts and _defaultAccountId. Never held while raising an event:
    // PropertyChanged and AccountsChanged are both fired after the lock is released (see
    // DefaultAccountId, AddAccount, RemoveAccount, Normalize). The lock is not reentrant, so a
    // subscriber invoked under it that read DefaultAccountId or called FindAccount would throw
    // LockRecursionException; the host settings engine does exactly that, because its DeepObserver
    // reads the property from inside its PropertyChanged handler and swallows the resulting
    // exception as a null value, which would then be persisted over the real setting.
    private readonly Lock _sync = new();

    // >0 while this class mutates Accounts under _sync. Accounts.CollectionChanged fires synchronously
    // inside such a mutation, and forwarding it right there would invoke subscribers under the lock.
    // The mutating method raises AccountsChanged once after releasing the lock instead. A collection
    // change that does not come from this class (the serializer populating Accounts on load) is
    // forwarded normally.
    private int _suppressAccountsChanged;

    private string? _defaultAccountId;

    private bool _showFullBodyInApproval = true;

    /// <summary>
    /// Identifier of the account used when a tool call does not specify one.
    /// </summary>
    public string? DefaultAccountId
    {
        get
        {
            lock (_sync)
            {
                return _defaultAccountId;
            }
        }

        set
        {
            // The comparison and the assignment happen under the lock, but SetProperty is deliberately
            // not used: it raises PropertyChanged synchronously, which would run the host DeepObserver
            // (and its read of this very property) while _sync is held.
            bool changed;
            lock (_sync)
            {
                changed = !EqualityComparer<string?>.Default.Equals(_defaultAccountId, value);
                _defaultAccountId = value;
            }

            if (!changed)
            {
                return;
            }

            // Both events are raised outside the lock (see _sync comment). PropertyChanged is what the
            // host settings engine observes to persist the value; AccountsChanged lets the UI refresh
            // the default marker.
            OnPropertyChanged();
            AccountsChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    /// <summary>
    /// Whether an approval card shows the full description of an event instead of a placeholder.
    /// </summary>
    /// <remarks>
    /// Full text is the default because it is what the user needs to decide. Turning it off keeps
    /// the card compact when descriptions are long.
    /// </remarks>
    public bool ShowFullBodyInApproval
    {
        get => _showFullBodyInApproval;
        set => SetProperty(ref _showFullBodyInApproval, value);
    }
    /// <summary>
    /// Raised whenever the account list or the default account changes.
    /// </summary>
    public event EventHandler? AccountsChanged;

    public OutlookSettings()
    {
        Accounts.CollectionChanged += OnAccountsCollectionChanged;
    }

    /// <summary>
    /// Thread-safe snapshot of the current accounts, taken under <c>_sync</c> so callers
    /// can enumerate safely without locking or enumerating the live collection.
    /// </summary>
    public IReadOnlyList<OutlookAccountSettings> SnapshotAccounts()
    {
        lock (_sync)
        {
            return Accounts.ToArray();
        }
    }

    /// <summary>
    /// Adds an account under <c>_sync</c>. Returns <see langword="false"/> when the same
    /// instance is already present (duplicate add is a no-op).
    /// </summary>
    public bool AddAccount(OutlookAccountSettings account)
    {
        ArgumentNullException.ThrowIfNull(account);

        bool added;
        lock (_sync)
        {
            Interlocked.Increment(ref _suppressAccountsChanged);
            try
            {
                added = !Accounts.Contains(account);
                if (added)
                {
                    Accounts.Add(account);
                }
            }
            finally
            {
                Interlocked.Decrement(ref _suppressAccountsChanged);
            }
        }

        // Raised outside the lock. The host still observes the underlying CollectionChanged inside the
        // lock, but that handler does not read anything guarded by _sync.
        if (added)
        {
            AccountsChanged?.Invoke(this, EventArgs.Empty);
        }

        return added;
    }

    /// <summary>
    /// Removes an account under <c>_sync</c>.
    /// </summary>
    public bool RemoveAccount(OutlookAccountSettings account)
    {
        if (account is null)
        {
            return false;
        }

        bool removed;
        lock (_sync)
        {
            Interlocked.Increment(ref _suppressAccountsChanged);
            try
            {
                removed = Accounts.Remove(account);
            }
            finally
            {
                Interlocked.Decrement(ref _suppressAccountsChanged);
            }
        }

        if (removed)
        {
            AccountsChanged?.Invoke(this, EventArgs.Empty);
        }

        return removed;
    }

    /// <summary>
    /// Restores invariants after loading and after every mutation: drops malformed
    /// entries (null items, null/empty ids) so one bad line in settings.json cannot
    /// crash startup, then re-points the default account at a surviving account.
    /// Runs on the load path, so it is kept quiet: filtered entries are simply dropped.
    /// </summary>
    public void Normalize()
    {
        var accountsChanged = false;
        var defaultChanged = false;
        lock (_sync)
        {
            Interlocked.Increment(ref _suppressAccountsChanged);
            try
            {
                // Drop malformed entries first: deserialization can produce null elements
                // or null/empty ids, and FindAccount would dereference them.
                for (var i = Accounts.Count - 1; i >= 0; i--)
                {
                    var item = Accounts[i];
                    if (item is null || string.IsNullOrWhiteSpace(item.Id))
                    {
                        Accounts.RemoveAt(i);
                        accountsChanged = true;
                    }
                }

                // The backing field is assigned directly because the property setter raises events, which
                // cannot happen while _sync is held. The change is published below, outside the lock.
                if (_defaultAccountId is not null && !Accounts.Any(a => string.Equals(a.Id, _defaultAccountId, StringComparison.OrdinalIgnoreCase)))
                {
                    _defaultAccountId = null;
                    defaultChanged = true;
                }

                if (_defaultAccountId is null && Accounts.Count > 0)
                {
                    _defaultAccountId = Accounts[0].Id;
                    defaultChanged = true;
                }
            }
            finally
            {
                Interlocked.Decrement(ref _suppressAccountsChanged);
            }
        }

        if (defaultChanged)
        {
            // PropertyChanged is what the host settings engine observes to persist a value. Assigning the
            // backing field alone left the re-pointed default in memory only, so the stale id survived on
            // disk and came back on the next start.
            OnPropertyChanged(nameof(DefaultAccountId));
        }

        if (accountsChanged || defaultChanged)
        {
            // Raised once, outside the lock (see _sync comment), instead of once per removed entry.
            AccountsChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    /// <summary>
    /// Finds an account by its identifier.
    /// </summary>
    public OutlookAccountSettings? FindAccount(string id)
    {
        lock (_sync)
        {
            return Accounts.FirstOrDefault(a => a is not null && string.Equals(a.Id, id, StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>
    /// Finds an account by its primary SMTP address.
    /// </summary>
    public OutlookAccountSettings? FindAccountByAddress(string address)
    {
        lock (_sync)
        {
            return Accounts.FirstOrDefault(a => a is not null && string.Equals(a.Address, address, StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>
    /// Resolves the account a tool call targets: an explicit address, an explicit id, or the default account.
    /// </summary>
    public OutlookAccountSettings? Resolve(string? account)
    {
        if (!string.IsNullOrWhiteSpace(account))
        {
            var trimmed = account.Trim();
            return FindAccount(trimmed) ?? FindAccountByAddress(trimmed);
        }

        var defaultId = DefaultAccountId;
        return defaultId is null ? null : FindAccount(defaultId);
    }

    /// <summary>
    /// Raised by <see cref="OutlookAccountSettings"/> whenever a policy changes.
    /// </summary>
    internal void NotifyAccountsChanged() => AccountsChanged?.Invoke(this, EventArgs.Empty);

    private void OnAccountsCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        // A mutation performed by this class raises AccountsChanged itself, after releasing _sync.
        if (Volatile.Read(ref _suppressAccountsChanged) != 0)
        {
            return;
        }

        AccountsChanged?.Invoke(this, EventArgs.Empty);
    }
}

/// <summary>
/// Non-sensitive metadata and permission policies of a single connected Microsoft account.
/// </summary>
public sealed class OutlookAccountSettings : ObservableObject
{
    private string _id = string.Empty;
    private string _address = string.Empty;
    private string _displayName = string.Empty;
    private string? _tenantId;
    private PermissionLevel _calendarRead = PermissionLevel.AlwaysAllow;
    private PermissionLevel _calendarWrite = PermissionLevel.Ask;
    private PermissionLevel _mailRead = PermissionLevel.AlwaysAllow;
    private PermissionLevel _mailSend = PermissionLevel.Ask;
    private PermissionLevel _mailWrite = PermissionLevel.Ask;
    private PermissionLevel _mailDelete = PermissionLevel.Ask;

    /// <summary>
    /// Stable Microsoft Graph user object identifier. Also the key of the stored token bundle.
    /// </summary>
    public string Id
    {
        get => _id;
        set => SetProperty(ref _id, value);
    }

    /// <summary>
    /// Primary SMTP address or user principal name.
    /// </summary>
    public string Address
    {
        get => _address;
        set => SetProperty(ref _address, value);
    }

    /// <summary>
    /// Display name reported by Microsoft Graph.
    /// </summary>
    public string DisplayName
    {
        get => _displayName;
        set => SetProperty(ref _displayName, value);
    }

    /// <summary>
    /// Home tenant identifier.
    /// </summary>
    public string? TenantId
    {
        get => _tenantId;
        set => SetProperty(ref _tenantId, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.CalendarRead"/>.</summary>
    public PermissionLevel CalendarRead
    {
        get => _calendarRead;
        set => SetProperty(ref _calendarRead, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.CalendarWrite"/>.</summary>
    public PermissionLevel CalendarWrite
    {
        get => _calendarWrite;
        set => SetProperty(ref _calendarWrite, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.MailRead"/>.</summary>
    public PermissionLevel MailRead
    {
        get => _mailRead;
        set => SetProperty(ref _mailRead, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.MailSend"/>.</summary>
    public PermissionLevel MailSend
    {
        get => _mailSend;
        set => SetProperty(ref _mailSend, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.MailWrite"/>.</summary>
    public PermissionLevel MailWrite
    {
        get => _mailWrite;
        set => SetProperty(ref _mailWrite, value);
    }

    /// <summary>Policy for <see cref="OutlookPermission.MailDelete"/>.</summary>
    public PermissionLevel MailDelete
    {
        get => _mailDelete;
        set => SetProperty(ref _mailDelete, value);
    }

    /// <summary>
    /// Reads the policy of a permission.
    /// </summary>
    public PermissionLevel GetLevel(OutlookPermission permission) => permission switch
    {
        OutlookPermission.CalendarRead => CalendarRead,
        OutlookPermission.CalendarWrite => CalendarWrite,
        OutlookPermission.MailRead => MailRead,
        OutlookPermission.MailSend => MailSend,
        OutlookPermission.MailWrite => MailWrite,
        OutlookPermission.MailDelete => MailDelete,
        _ => PermissionLevel.AlwaysDeny
    };

    /// <summary>
    /// Writes the policy of a permission.
    /// </summary>
    public void SetLevel(OutlookPermission permission, PermissionLevel level)
    {
        switch (permission)
        {
            case OutlookPermission.CalendarRead:
                CalendarRead = level;
                break;
            case OutlookPermission.CalendarWrite:
                CalendarWrite = level;
                break;
            case OutlookPermission.MailRead:
                MailRead = level;
                break;
            case OutlookPermission.MailSend:
                MailSend = level;
                break;
            case OutlookPermission.MailWrite:
                MailWrite = level;
                break;
            case OutlookPermission.MailDelete:
                MailDelete = level;
                break;
        }
    }

    /// <summary>
    /// Applies the built-in defaults to every capability.
    /// </summary>
    public void ResetToDefaults()
    {
        foreach (var permission in OutlookPermissionCatalog.All)
        {
            SetLevel(permission, OutlookPermissionCatalog.GetDefault(permission));
        }
    }

    /// <summary>
    /// The display label of the account.
    /// </summary>
    [JsonIgnore]
    [DeepObserverIgnore]
    public string Label => string.IsNullOrWhiteSpace(DisplayName) || string.Equals(DisplayName, Address, StringComparison.OrdinalIgnoreCase)
        ? Address
        : $"{DisplayName} <{Address}>";
}