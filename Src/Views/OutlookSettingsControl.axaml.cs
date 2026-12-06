using Avalonia.Controls;
using Everywhere.Configuration;

namespace Outlook.Views;

/// <summary>
/// The Outlook mod settings view: connected accounts with a settings dropdown menu, the permission
/// management panel and the connect button.
/// </summary>
public partial class OutlookSettingsControl : UserControl, ISettingsControl
{
    /// <summary>
    /// Creates the view. The data context is supplied through <see cref="SettingsControlItem.ControlDataContext"/>.
    /// </summary>
    public OutlookSettingsControl()
    {
        InitializeComponent();
    }

    /// <inheritdoc />
    public Control CreateControl() => new OutlookSettingsControl();
}