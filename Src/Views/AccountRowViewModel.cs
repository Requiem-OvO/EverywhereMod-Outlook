using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using Avalonia.Threading;
using Avalonia.Data.Converters;
using Tabler.Avalonia;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Everywhere.I18N;
using Outlook.Configuration;

namespace Outlook.Views;

/// <summary>
/// One account row in the mod settings page: label, connection state, the settings dropdown menu
/// and the expandable permission panel.
/// </summary>
public sealed class AccountRowViewModel : ObservableObject
{
    private readonly OutlookAccountManager _manager;
    private readonly Action<AccountRowViewModel> _onChanged;
    private bool _isPermissionPanelOpen;

    public AccountRowViewModel(OutlookAccountSettings account, OutlookAccountManager manager, Action<AccountRowViewModel> onChanged)
    {
        Account = account;
        _manager = manager;
        _onChanged = onChanged;

        PermissionRows = new ObservableCollection<PermissionRowViewModel>(
            OutlookPermissionCatalog.All.Select(p => new PermissionRowViewModel(account, p, this)));

        TogglePermissionPanelCommand = new RelayCommand(() => IsPermissionPanelOpen = !IsPermissionPanelOpen);
        DisconnectCommand = new AsyncRelayCommand(DisconnectAsync);
        SetDefaultCommand = new RelayCommand(SetDefault, () => !IsDefault);

        _manager.Changed += OnManagerChanged;
    }

    /// <summary>The underlying persisted account.</summary>
    public OutlookAccountSettings Account { get; }

    /// <summary>Address of the account.</summary>
    public string Address => Account.Address;

    /// <summary>Display name of the account.</summary>
    public string DisplayName => Account.DisplayName;

    /// <summary>Whether the account is the one used when a tool call omits the account argument.</summary>
    public bool IsDefault =>
        string.Equals(_manager.Settings.DefaultAccountId, Account.Id, StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether a usable token exists for the account.</summary>
    public bool IsConnected => _manager.TryGetSession(Account.Id) is not null;

    /// <summary>Whether the permission panel is expanded.</summary>
    public bool IsPermissionPanelOpen
    {
        get => _isPermissionPanelOpen;
        set
        {
            if (SetProperty(ref _isPermissionPanelOpen, value))
            {
                OnPropertyChanged(nameof(IsPermissionPanelOpen));
            }
        }
    }

    /// <summary>The six permission rows.</summary>
    public ObservableCollection<PermissionRowViewModel> PermissionRows { get; }

    /// <summary>Expands or collapses the permission panel.</summary>
    public IRelayCommand TogglePermissionPanelCommand { get; }

    /// <summary>Removes the account and its stored tokens.</summary>
    public IAsyncRelayCommand DisconnectCommand { get; }

    /// <summary>Makes this account the default one used when a tool call omits the account.</summary>
    public IRelayCommand SetDefaultCommand { get; }

    /// <summary>Localized label for the disconnect button.</summary>
    public IDynamicLocaleKey DisconnectText { get; } = new DynamicLocaleKey("Outlook_Settings_Disconnect");

    /// <summary>Localized label for the set default button.</summary>
    public IDynamicLocaleKey SetDefaultText { get; } = new DynamicLocaleKey("Outlook_Settings_SetDefault");

    /// <summary>
    /// Detaches the manager subscription. Must be called when the row is discarded.
    /// </summary>
    public void Detach()
    {
        _manager.Changed -= OnManagerChanged;
        foreach (var row in PermissionRows)
        {
            row.Detach();
        }
    }

    /// <summary>
    /// Notifies the parent that the policies of this account changed.
    /// </summary>
    public void NotifyPolicyChanged() => _onChanged(this);

    private Task DisconnectAsync()
    {
        _manager.Disconnect(Account.Id);
        return Task.CompletedTask;
    }

    private void SetDefault() => _manager.SetDefault(Account.Id);

    private void OnManagerChanged(object? sender, EventArgs e)
    {
        if (Dispatcher.UIThread.CheckAccess())
        {
            OnPropertyChanged(nameof(IsDefault));
            OnPropertyChanged(nameof(IsConnected));
        }
        else
        {
            Dispatcher.UIThread.Post(() =>
            {
                OnPropertyChanged(nameof(IsDefault));
                OnPropertyChanged(nameof(IsConnected));
            });
        }
    }
}

/// <summary>
/// One permission row: the capability name and its three-state selector.
/// </summary>
public sealed class PermissionRowViewModel : ObservableObject
{
    private readonly OutlookAccountSettings _account;
    private readonly AccountRowViewModel _owner;
    private PermissionLevel _level;

    public PermissionRowViewModel(OutlookAccountSettings account, OutlookPermission permission, AccountRowViewModel owner)
    {
        _account = account;
        _owner = owner;
        Permission = permission;
        PermissionKey = new DynamicLocaleKey($"Outlook_Permission_{permission}");
        _level = account.GetLevel(permission);
        _account.PropertyChanged += OnAccountPropertyChanged;
    }

    /// <summary>The capability this row configures.</summary>
    public OutlookPermission Permission { get; }

    /// <summary>The three available policies.</summary>
    public IReadOnlyList<PermissionLevel> Levels { get; } =
        [PermissionLevel.AlwaysAllow, PermissionLevel.Ask, PermissionLevel.AlwaysDeny];

    /// <summary>The localized name of the capability.</summary>
    public IDynamicLocaleKey PermissionKey { get; }

    /// <summary>The localized label of a policy, used by the selector.</summary>
    public static string GetLevelLabel(PermissionLevel level) =>
        new DynamicLocaleKey($"Outlook_Level_{level}").ToString() ?? level.ToString();

    /// <summary>The active policy.</summary>
    public PermissionLevel Level
    {
        get => _level;
        set
        {
            if (_level == value)
            {
                return;
            }

            _level = value;
            _account.SetLevel(Permission, value);
            OnPropertyChanged();
            _owner.NotifyPolicyChanged();
        }
    }

    /// <summary>
    /// Detaches the account subscription. Must be called when the row is discarded.
    /// </summary>
    public void Detach() => _account.PropertyChanged -= OnAccountPropertyChanged;

    private void OnAccountPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        var current = _account.GetLevel(Permission);
        if (current != _level)
        {
            _level = current;
            OnPropertyChanged(nameof(Level));
        }
    }
}

/// <summary>
/// Renders a <see cref="PermissionLevel"/> as its localized label.
/// </summary>
public sealed class PermissionLevelLabelConverter : IValueConverter
{
    /// <summary>A shared instance for XAML.</summary>
    public static PermissionLevelLabelConverter Instance { get; } = new();

    /// <inheritdoc />
    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        value is PermissionLevel level
            ? new DynamicLocaleKey($"Outlook_Level_{level}").ToString() ?? level.ToString()
            : value?.ToString();

    /// <inheritdoc />
    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}

/// <summary>
/// Converts a boolean (expanded state) to a chevron icon kind.
/// </summary>
public sealed class ChevronKindConverter : IValueConverter
{
    /// <summary>A shared instance for XAML.</summary>
    public static ChevronKindConverter Instance { get; } = new();

    /// <inheritdoc />
    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        value is true ? TablerIconKind.ChevronDown : TablerIconKind.ChevronRight;

    /// <inheritdoc />
    public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}