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
    /// Connected accounts.
    /// </summary>
    public ObservableCollection<OutlookAccountSettings> Accounts { get; set; } = [];

    private string? _defaultAccountId;

    private bool _showFullBodyInApproval = true;

    /// <summary>
    /// Identifier of the account used when a tool call does not specify one.
    /// </summary>
    public string? DefaultAccountId
    {
        get => _defaultAccountId;
        set => SetProperty(ref _defaultAccountId, value);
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
    /// Restores invariants after loading and after every mutation.
    /// </summary>
    public void Normalize()
    {
        if (DefaultAccountId is not null && FindAccount(DefaultAccountId) is null)
        {
            DefaultAccountId = null;
        }

        if (DefaultAccountId is null && Accounts.Count > 0)
        {
            DefaultAccountId = Accounts[0].Id;
        }
    }

    /// <summary>
    /// Finds an account by its identifier.
    /// </summary>
    public OutlookAccountSettings? FindAccount(string id) =>
        Accounts.FirstOrDefault(a => string.Equals(a.Id, id, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Finds an account by its primary SMTP address.
    /// </summary>
    public OutlookAccountSettings? FindAccountByAddress(string address) =>
        Accounts.FirstOrDefault(a => string.Equals(a.Address, address, StringComparison.OrdinalIgnoreCase));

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

        return DefaultAccountId is null ? null : FindAccount(DefaultAccountId);
    }

    /// <summary>
    /// Raised by <see cref="OutlookAccountSettings"/> whenever a policy changes.
    /// </summary>
    internal void NotifyAccountsChanged() => AccountsChanged?.Invoke(this, EventArgs.Empty);

    private void OnAccountsCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e) => AccountsChanged?.Invoke(this, EventArgs.Empty);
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