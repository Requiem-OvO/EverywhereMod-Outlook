using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Templates;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Markup.Xaml.MarkupExtensions;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Everywhere.Configuration;
using Everywhere.I18N;
using Outlook.Configuration;
using Outlook.I18N;
using Tabler.Avalonia;

namespace Outlook.Views;

/// <summary>
/// Settings control that displays a dynamic list of connected accounts with expandable permission panels.
/// Theme resources are bound with <see cref="DynamicResourceExtension"/> exactly like the host does, so they
/// resolve when the control is attached and follow light/dark switching.
/// </summary>
public sealed class AccountListSettingsControl : UserControl, ISettingsControl
{
    private readonly OutlookAccountManager _manager;

    public AccountListSettingsControl(OutlookAccountManager manager)
    {
        _manager = manager;
        BuildUI();
        _manager.Changed += OnManagerChanged;
    }

    public Control CreateControl() => this;

    private void BuildUI()
    {
        var root = new StackPanel { Spacing = 8 };

        foreach (var account in _manager.Settings.Accounts)
        {
            root.Children.Add(CreateAccountRow(account));
        }

        // Empty state
        if (_manager.Settings.Accounts.Count == 0)
        {
            root.Children.Add(new TextBlock
            {
                Text = new DynamicLocaleKey("Outlook_Settings_Empty").ToString(),
                FontSize = 12,
                [!TextBlock.ForegroundProperty] = new DynamicResourceExtension("MutedColor"),
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 8)
            });
        }

        // Connect button
        var connectButton = new Button
        {
            Content = new DynamicLocaleKey("Outlook_Settings_Connect").ToString(),
            HorizontalAlignment = HorizontalAlignment.Left,
            Margin = new Thickness(0, 8, 0, 0)
        };
        connectButton.Click += async (_, _) =>
        {
            try
            {
                await _manager.ConnectAsync(null, CancellationToken.None);
            }
            catch (Exception)
            {
                // Error handled by manager
            }
        };
        root.Children.Add(connectButton);

        Content = root;
    }

    private Control CreateAccountRow(OutlookAccountSettings account)
    {
        var isDefault = string.Equals(_manager.Settings.DefaultAccountId, account.Id, StringComparison.OrdinalIgnoreCase);

        // Header row (clickable to expand)
        var headerButton = new Button
        {
            HorizontalAlignment = HorizontalAlignment.Stretch,
            HorizontalContentAlignment = HorizontalAlignment.Stretch,
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Cursor = new Cursor(StandardCursorType.Hand),
            Padding = new Thickness(16)
        };

        var headerGrid = new Grid
        {
            ColumnDefinitions = new ColumnDefinitions("*,Auto")
        };

        var accountInfo = new StackPanel
        {
            VerticalAlignment = VerticalAlignment.Center,
            Spacing = 2
        };
        accountInfo.Children.Add(new TextBlock
        {
            Text = account.DisplayName,
            FontWeight = FontWeight.SemiBold,
            TextTrimming = TextTrimming.CharacterEllipsis
        });
        accountInfo.Children.Add(new TextBlock
        {
            Text = account.Address,
            FontSize = 12,
            [!TextBlock.ForegroundProperty] = new DynamicResourceExtension("MutedColor"),
            TextTrimming = TextTrimming.CharacterEllipsis
        });
        Grid.SetColumn(accountInfo, 0);
        headerGrid.Children.Add(accountInfo);

        var rightPanel = new StackPanel
        {
            VerticalAlignment = VerticalAlignment.Center,
            Orientation = Orientation.Horizontal,
            Spacing = 8
        };

        if (isDefault)
        {
            rightPanel.Children.Add(new TextBlock
            {
                Text = new DynamicLocaleKey("Outlook_Settings_Default").ToString(),
                VerticalAlignment = VerticalAlignment.Center,
                FontSize = 12,
                [!TextBlock.ForegroundProperty] = new DynamicResourceExtension("MutedColor")
            });
        }

        var chevronIcon = new TablerIcon
        {
            VerticalAlignment = VerticalAlignment.Center,
            [!TablerIcon.ForegroundProperty] = new DynamicResourceExtension("MutedColor"),
            Kind = TablerIconKind.ChevronRight,
            Size = 16
        };
        rightPanel.Children.Add(chevronIcon);
        Grid.SetColumn(rightPanel, 1);
        headerGrid.Children.Add(rightPanel);

        headerButton.Content = headerGrid;

        // Permission panel (initially hidden)
        var permissionPanel = new StackPanel
        {
            Spacing = 6,
            IsVisible = false,
            Margin = new Thickness(16, 0, 16, 16)
        };

        foreach (var permission in OutlookPermissionCatalog.All)
        {
            permissionPanel.Children.Add(CreatePermissionRow(account, permission));
        }

        // Action buttons
        var actionPanel = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right,
            Spacing = 8,
            Margin = new Thickness(0, 8, 0, 0)
        };

        if (!isDefault)
        {
            var setDefaultButton = new Button
            {
                Content = new DynamicLocaleKey("Outlook_Settings_SetDefault").ToString(),
                Classes = { "Compact" }
            };
            setDefaultButton.Click += (_, _) =>
            {
                _manager.SetDefault(account.Id);
            };
            actionPanel.Children.Add(setDefaultButton);
        }

        var disconnectButton = new Button
        {
            Classes = { "Compact" }
        };
        var disconnectContent = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 6
        };
        disconnectContent.Children.Add(new TablerIcon
        {
            VerticalAlignment = VerticalAlignment.Center,
            Kind = TablerIconKind.Trash,
            Size = 16,
            [!TablerIcon.ForegroundProperty] = new DynamicResourceExtension("DestructiveColor")
        });
        disconnectContent.Children.Add(new TextBlock
        {
            VerticalAlignment = VerticalAlignment.Center,
            Text = new DynamicLocaleKey("Outlook_Settings_Disconnect").ToString(),
            [!TextBlock.ForegroundProperty] = new DynamicResourceExtension("DestructiveColor")
        });
        disconnectButton.Content = disconnectContent;
        disconnectButton.Click += (_, _) =>
        {
            _manager.Disconnect(account.Id);
        };
        actionPanel.Children.Add(disconnectButton);
        permissionPanel.Children.Add(actionPanel);

        // Toggle expand/collapse
        var isExpanded = false;
        headerButton.Click += (_, _) =>
        {
            isExpanded = !isExpanded;
            permissionPanel.IsVisible = isExpanded;
            chevronIcon.Kind = isExpanded ? TablerIconKind.ChevronDown : TablerIconKind.ChevronRight;
        };

        var row = new StackPanel { Spacing = 0 };
        row.Children.Add(headerButton);
        row.Children.Add(permissionPanel);

        // Border wrapper using official resources
        var border = new Border
        {
            Padding = new Thickness(0),
            [!Border.BackgroundProperty] = new DynamicResourceExtension("SettingsItemBackgroundColor"),
            [!Border.BorderBrushProperty] = new DynamicResourceExtension("BorderColor30"),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(24),
            Child = row
        };

        return border;
    }

    private Control CreatePermissionRow(OutlookAccountSettings account, OutlookPermission permission)
    {
        var grid = new Grid
        {
            ColumnDefinitions = new ColumnDefinitions("*,Auto")
        };

        var label = new TextBlock
        {
            Text = new DynamicLocaleKey($"Outlook_Permission_{permission}").ToString(),
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(label, 0);
        grid.Children.Add(label);

        var comboBox = new ComboBox
        {
            MinWidth = 180,
            VerticalAlignment = VerticalAlignment.Center,
            // Items carry a localized caption so the list never shows the raw enum names.
            ItemsSource = LevelOptions,
            ItemTemplate = new FuncDataTemplate<LevelOption>((option, _) => new TextBlock { Text = option?.Caption }),
            SelectedItem = LevelOptions.FirstOrDefault(o => o.Level == account.GetLevel(permission))
        };

        comboBox.SelectionChanged += (_, e) =>
        {
            if (e.AddedItems.Count > 0 && e.AddedItems[0] is LevelOption { Level: var newLevel })
            {
                account.SetLevel(permission, newLevel);
            }
        };

        Grid.SetColumn(comboBox, 1);
        grid.Children.Add(comboBox);

        return grid;
    }

    /// <summary>
    /// One entry of a permission ComboBox: the policy plus its localized caption.
    /// </summary>
    private sealed record LevelOption(PermissionLevel Level, string Caption);

    /// <summary>
    /// The selectable policies with their captions resolved for the current language.
    /// Resolved on every access so a language change is picked up the next time the list is built.
    /// </summary>
    private static IReadOnlyList<LevelOption> LevelOptions =>
    [
        new LevelOption(PermissionLevel.AlwaysAllow, LocaleKey.Outlook_Level_AlwaysAllow.I18N()),
        new LevelOption(PermissionLevel.Ask, LocaleKey.Outlook_Level_Ask.I18N()),
        new LevelOption(PermissionLevel.AlwaysDeny, LocaleKey.Outlook_Level_AlwaysDeny.I18N())
    ];

    private void OnManagerChanged(object? sender, EventArgs e)
    {
        // Rebuild the whole content instead of mutating a parent panel: the host wraps this control in a
        // SettingsControlPresenter, so Parent is never the list panel. Posting also keeps the visual
        // tree from being replaced while a click event is still being routed.
        Dispatcher.UIThread.Post(BuildUI);
    }
}