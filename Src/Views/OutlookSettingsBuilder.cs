using Everywhere.Configuration;
using Everywhere.I18N;
using Outlook.I18N;

namespace Outlook.Views;

/// <summary>
/// Builds the <see cref="SettingsItems"/> tree registered with the host mod settings registry and
/// keeps it in sync with the account list.
/// </summary>
public sealed class OutlookSettingsBuilder : IDisposable
{
    private readonly OutlookAccountManager _manager;
    private readonly OutlookSettingsViewModel _viewModel;
    private readonly SettingsItems _items;
    private readonly SettingsGroupItem _accountsGroup;
    private int _isDisposed;

    public OutlookSettingsBuilder(OutlookAccountManager manager)
    {
        _manager = manager;
        _viewModel = new OutlookSettingsViewModel(manager);

        _accountsGroup = new SettingsGroupItem
        {
            GroupName = "Connected accounts",
            HeaderKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AccountsHeader),
            DescriptionKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AccountsDescription)
        };

        var controlItem = new SettingsControlItem(new OutlookSettingsControl())
        {
            ControlDataContext = _viewModel
        };
        _accountsGroup.Children = [controlItem];

        var infoGroup = new SettingsGroupItem
        {
            GroupName = "About",
            HeaderKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AboutHeader),
            DescriptionKey = new DynamicLocaleKey(LocaleKey.Outlook_Settings_AboutDescription)
        };

        _items = [_accountsGroup, infoGroup];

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
        _viewModel.Dispose();
    }

    private void OnManagerChanged(object? sender, EventArgs e)
    {
        // The observable account collection already drives the row list; nothing else to do here.
    }
}