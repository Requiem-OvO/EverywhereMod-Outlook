using System.Collections.ObjectModel;
using System.ComponentModel;
using Avalonia.Threading;
using Everywhere.Configuration;
using Everywhere.I18N;
using Outlook.Configuration;
using Outlook.I18N;

namespace Outlook.Views;

/// <summary>
/// Builds the <see cref="SettingsItems"/> tree registered with the host mod settings registry.
/// Uses SettingsControlItem with custom AccountListSettingsControl for dynamic account list.
/// </summary>
public sealed class OutlookSettingsBuilder : IDisposable
{
    private readonly OutlookAccountManager _manager;
    private readonly SettingsItems _items;
    private readonly SettingsGroupItem _accountsGroup;
    private int _isDisposed;

    public OutlookSettingsBuilder(OutlookAccountManager manager)
    {
        _manager = manager;

        _accountsGroup = new SettingsGroupItem
        {
            // GroupName doubles as the resource key resolved by SettingsGroupItem.GroupKey, so it must
            // name a key present in Strings.resx rather than a literal caption.
            GroupName = LocaleKey.Outlook_Settings_AccountsHeader,
            HeaderKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AccountsHeader),
            DescriptionKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AccountsDescription)
        };

        var control = new AccountListSettingsControl(_manager);
        var controlItem = new SettingsControlItem(control)
        {
            ControlDataContext = _manager
        };

        _accountsGroup.Children = [controlItem];
        _items = [_accountsGroup];

        _manager.Changed += OnManagerChanged;
    }

    /// <summary>
    /// The settings items registered with <c>IModSettingsRegistry</c>.
    /// </summary>
    public SettingsItems Items => _items;

    /// <inheritdoc />
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        _manager.Changed -= OnManagerChanged;
    }

    private void OnManagerChanged(object? sender, EventArgs e)
    {
        // AccountListSettingsControl handles its own refresh
    }
}