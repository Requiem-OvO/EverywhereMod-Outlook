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
using Outlook.Authentication;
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
    // Backs the error line shown after a failed connect / disconnect. The line is rebuilt
    // by BuildUI, so the text must live here rather than on a TextBlock that
    // OnManagerChanged would discard (notably after a Disconnect that already removed
    // the account). A null message hides the line.
    private string? _errorText;
    // Guards against two concurrent interactive sign-in flows from rapid clicks. Disabling
    // the Connect button alone is not enough, because the handler runs asynchronously and
    // the button is only disabled after this check.
    private bool _isConnecting;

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

        // Snapshot under the settings lock; never enumerate the live collection, which a
        // concurrent Connect/Disconnect can mutate while this control is rebuilding.
        var accounts = _manager.Settings.SnapshotAccounts();
        foreach (var account in accounts)
        {
            root.Children.Add(CreateAccountRow(account));
        }

        // Empty state
        if (accounts.Count == 0)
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
            Margin = new Thickness(0)
        };
        var cancelButton = new Button
        {
            Content = new DynamicLocaleKey("Outlook_Settings_Cancel").ToString(),
            HorizontalAlignment = HorizontalAlignment.Left,
            Margin = new Thickness(0),
            IsVisible = false
        };
        // Created per BuildUI but backed by _errorText, so the displayed error survives
        // the full rebuild that every manager change triggers.
        var statusText = new TextBlock
        {
            FontSize = 12,
            [!TextBlock.ForegroundProperty] = new DynamicResourceExtension("DestructiveColor"),
            TextWrapping = TextWrapping.Wrap,
            Margin = new Thickness(0, 8, 0, 0)
        };
        var connectRow = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 8,
            Margin = new Thickness(0, 8, 0, 0)
        };
        connectRow.Children.Add(connectButton);
        connectRow.Children.Add(cancelButton);
        root.Children.Add(connectRow);

        CancellationTokenSource? connectCts = null;
        // The token source is owned by this handler but must outlive the click closure so
        // the Cancel button can signal it while the sign-in is running. The Connect handler
        // disposes it in a finally block once the await completes, i.e. only after no one
        // can call Cancel or pass the token to ConnectAsync anymore.
        connectButton.Click += async (_, _) =>
        {
            if (_isConnecting)
            {
                return;
            }

            _isConnecting = true;
            _errorText = null;
            connectCts = new CancellationTokenSource();
            var localCts = connectCts;
            connectButton.IsEnabled = false;
            cancelButton.IsVisible = true;
            statusText.Text = new DynamicLocaleKey("Outlook_Settings_Connecting").ToString();
            try
            {
                // The secret-store outage is reported upfront so the user is not sent to
                // the browser for a flow that will fail before it starts.
                if (!_manager.SecretStoreAvailable)
                {
                    _errorText = new DynamicLocaleKey("Outlook_Settings_SecretStoreUnavailable").ToString();
                    statusText.Text = _errorText;
                    return;
                }

                try
                {
                    await _manager.ConnectAsync(null, localCts.Token);
                }
                catch (OperationCanceledException)
                {
                    // The token source is owned by this handler; the cancellation is
                    // reported rather than treated as an unexpected failure.
                    _errorText = new DynamicLocaleKey("Outlook_Settings_ConnectCancelled").ToString();
                    statusText.Text = _errorText;
                    return;
                }
                catch (OutlookAuthenticationException e)
                {
                    // Already a user-readable message; show it directly.
                    _errorText = $"{new DynamicLocaleKey("Outlook_Settings_ConnectFailed").ToString()}: {e.Message}";
                    statusText.Text = _errorText;
                    return;
                }
                catch (Exception e)
                {
                    _errorText = $"{new DynamicLocaleKey("Outlook_Settings_ConnectFailed").ToString()}: {e.Message}";
                    statusText.Text = _errorText;
                    return;
                }

                statusText.Text = null;
            }
            finally
            {
                localCts.Dispose();
                if (ReferenceEquals(connectCts, localCts))
                {
                    connectCts = null;
                }

                _isConnecting = false;
                connectButton.IsEnabled = true;
                cancelButton.IsVisible = false;
            }
        };
        cancelButton.Click += (_, _) =>
        {
            // The cancellation itself is caught by the Connect handler above; the Cancel
            // button only needs to signal the token source so the loopback wait aborts.
            connectCts?.Cancel();
        };

        if (!string.IsNullOrEmpty(_errorText))
        {
            statusText.Text = _errorText;
        }

        root.Children.Add(statusText);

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
            // Disconnect may report that the account was removed but its token could not
            // be confirmed deleted. The account row is gone in that case (Changed already
            // triggered a rebuild), so the failure is shown on the shared error line
            // instead of looking like a clean disconnect.
            try
            {
                _manager.Disconnect(account.Id);
                _errorText = null;
            }
            catch (OutlookAuthenticationException e)
            {
                _errorText = $"{new DynamicLocaleKey("Outlook_Settings_DisconnectFailed").ToString()}: {e.Message}";
                // Rebuild immediately so the error is visible even if Changed does not
                // rebuild again (e.g. a failure before any settings mutation).
                BuildUI();
            }
            catch (Exception e)
            {
                _errorText = $"{new DynamicLocaleKey("Outlook_Settings_DisconnectFailed").ToString()}: {e.Message}";
                BuildUI();
            }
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