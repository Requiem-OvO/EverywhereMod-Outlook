using Avalonia.Threading;
using Everywhere.Chat.Plugins;
using Everywhere.Common;
using Everywhere.Configuration;
using Everywhere.Configuration.Engine;
using Everywhere.I18N;
using Everywhere.Modding.Abstractions;
using Microsoft.Extensions.DependencyInjection;
using Outlook.Configuration;
using Outlook.Tools;
using Outlook.Views;

namespace Outlook;

/// <summary>
/// Entry point of the Outlook mod. Wires the localized resources, the settings engine, the settings page,
/// the account manager and the chat plugin, and reverses every registration during teardown.
/// </summary>
public sealed class OutlookMod : IMod, IAsyncDisposable
{
    private IModContext? _context;
    private SettingsEngine<OutlookSettings>? _settingsEngine;
    private OutlookAccountManager? _accountManager;
    private OutlookSettingsBuilder? _settingsBuilder;
    private OutlookChatPlugin? _plugin;
    private IAsyncDisposable? _pluginRegistration;
    private IAsyncDisposable? _settingsRegistration;
    private IDisposable? _localeRegistration;
    private int _isDisposed;

    /// <inheritdoc />
    public async ValueTask InitializeAsync(IModContext context, CancellationToken cancellationToken)
    {
        _context = context;

        _localeRegistration = LocaleManager.RegisterProvider(
            typeof(OutlookMod).Assembly,
            static () => new ResourceManagerLocaleResourceProvider(
                "Outlook.I18N.Strings",
                typeof(OutlookMod).Assembly));
        context.Register(_localeRegistration);

        var settings = new OutlookSettings();
        _settingsEngine = await context.OpenSettingsAsync(
                settings,
                new SemanticVersion(1),
                OutlookSettingsJsonContext.Default.Options,
                new ReflectionSettingsDescriptorProvider(),
                settingsFileName: "settings.json",
                cancellationToken: cancellationToken)
            .ConfigureAwait(false);

        settings.Normalize();

        _accountManager = new OutlookAccountManager(settings);
        context.Register(_accountManager);

        // ModActivation runs InitializeAsync on a background thread (Task.Run). The settings items are
        // Avalonia objects and the registry materializes the settings view immediately, so both the
        // builder and the registration must happen on the UI thread.
        var settingsRegistry = context.Services.GetService<IModSettingsRegistry>();
        await Dispatcher.UIThread.InvokeAsync(() =>
        {
            _settingsBuilder = new OutlookSettingsBuilder(_accountManager);
            if (settingsRegistry is not null)
            {
                _settingsRegistration = settingsRegistry.Register(context, () => _settingsBuilder.Items);
            }
        });

        context.Register(_settingsBuilder!);

        _plugin = new OutlookChatPlugin(new ToolContext(_accountManager, new PermissionGate()));
        _pluginRegistration = context.Services.GetRequiredService<IChatPluginManager>().RegisterChatPlugin(_plugin);
    }

    /// <inheritdoc />
    public async ValueTask DisposeAsync()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        try
        {
            if (_settingsRegistration is { } settingsRegistration)
            {
                await settingsRegistration.DisposeAsync().ConfigureAwait(false);
                _settingsRegistration = null;
            }

            if (_pluginRegistration is { } pluginRegistration)
            {
                if (_context?.StopReason == ModStopReason.Exit)
                {
                    await pluginRegistration.DisposeAsync().ConfigureAwait(false);
                }
                else
                {
                    // Detach the plugin on the UI thread so the Chat Plugins settings page releases its bindings.
                    await Dispatcher.UIThread.InvokeAsync(async () => await pluginRegistration.DisposeAsync()).ConfigureAwait(false);
                }

                _pluginRegistration = null;
            }

            _plugin?.Dispose();
            _plugin = null;

            _settingsBuilder?.Dispose();
            _settingsBuilder = null;

            _accountManager?.Dispose();
            _accountManager = null;
        }
        finally
        {
            // Always flush settings, including on application exit where the reversal queue is skipped.
            if (_settingsEngine is { } engine)
            {
                await engine.DisposeAsync().ConfigureAwait(false);
                _settingsEngine = null;
            }

            _context = null;
        }
    }
}