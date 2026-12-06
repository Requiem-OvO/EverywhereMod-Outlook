using System.Collections.ObjectModel;
using System.Collections.Specialized;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Outlook.Authentication;
using Outlook.Configuration;

namespace Outlook.Views;

/// <summary>
/// View model of the mod settings page: the connected account list, the connect button and the
/// per-account dropdown menu actions.
/// </summary>
public sealed class OutlookSettingsViewModel : ObservableObject, IDisposable
{
    private readonly OutlookAccountManager _manager;
    private CancellationTokenSource? _connectCancellation;
    private bool _isConnecting;
    private string? _statusMessage;
    private bool _statusIsError;
    private int _isDisposed;

    public OutlookSettingsViewModel(OutlookAccountManager manager)
    {
        _manager = manager;

        ConnectCommand = new AsyncRelayCommand(ConnectAsync, () => !IsConnecting);
        CancelConnectCommand = new RelayCommand(CancelConnect, () => IsConnecting);

        _manager.Settings.Accounts.CollectionChanged += OnAccountsCollectionChanged;
        _manager.Changed += OnManagerChanged;
        RebuildRows();
    }

    /// <summary>Rows of the connected account list.</summary>
    public ObservableCollection<AccountRowViewModel> Accounts { get; } = [];

    /// <summary>Starts the interactive sign-in flow.</summary>
    public IAsyncRelayCommand ConnectCommand { get; }

    /// <summary>Cancels a sign-in flow that is waiting for the browser.</summary>
    public IRelayCommand CancelConnectCommand { get; }

    /// <summary>Whether a sign-in flow is currently running.</summary>
    public bool IsConnecting
    {
        get => _isConnecting;
        private set
        {
            if (SetProperty(ref _isConnecting, value))
            {
                ConnectCommand.NotifyCanExecuteChanged();
                CancelConnectCommand.NotifyCanExecuteChanged();
            }
        }
    }

    /// <summary>The last status or error message shown under the account list.</summary>
    public string? StatusMessage
    {
        get => _statusMessage;
        private set => SetProperty(ref _statusMessage, value);
    }

    /// <summary>Whether <see cref="StatusMessage"/> describes a failure.</summary>
    public bool StatusIsError
    {
        get => _statusIsError;
        private set => SetProperty(ref _statusIsError, value);
    }

    /// <summary>Whether the host secret store is available.</summary>
    public bool SecretStoreAvailable => _manager.SecretStoreAvailable;

    /// <summary>
    /// Detaches every subscription. Must be called before the settings view is discarded.
    /// </summary>
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _isDisposed, 1) != 0)
        {
            return;
        }

        _manager.Settings.Accounts.CollectionChanged -= OnAccountsCollectionChanged;
        _manager.Changed -= OnManagerChanged;

        foreach (var row in Accounts)
        {
            row.Detach();
        }

        Accounts.Clear();
        _connectCancellation?.Dispose();
    }

    private async Task ConnectAsync()
    {
        if (IsConnecting)
        {
            return;
        }

        _connectCancellation?.Dispose();
        _connectCancellation = new CancellationTokenSource(TimeSpan.FromMinutes(5));

        IsConnecting = true;
        StatusIsError = false;
        StatusMessage = "Waiting for sign-in in your browser…";

        try
        {
            var account = await _manager.ConnectAsync(null, _connectCancellation.Token).ConfigureAwait(true);
            StatusIsError = false;
            StatusMessage = $"Connected {account.Address}.";
        }
        catch (OperationCanceledException)
        {
            StatusIsError = true;
            StatusMessage = "Sign-in was cancelled or timed out.";
        }
        catch (OutlookAuthenticationException e)
        {
            StatusIsError = true;
            StatusMessage = e.Message;
        }
        catch (Exception e)
        {
            StatusIsError = true;
            StatusMessage = $"Sign-in failed: {e.Message}";
        }
        finally
        {
            IsConnecting = false;
        }
    }

    private void CancelConnect() => _connectCancellation?.Cancel();

    private void OnAccountsCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e) => RebuildRows();

    private void OnManagerChanged(object? sender, EventArgs e)
    {
        if (Dispatcher.UIThread.CheckAccess())
        {
            OnPropertyChanged(nameof(SecretStoreAvailable));
        }
        else
        {
            Dispatcher.UIThread.Post(() => OnPropertyChanged(nameof(SecretStoreAvailable)));
        }
    }

    private void RebuildRows()
    {
        if (Volatile.Read(ref _isDisposed) != 0)
        {
            return;
        }

        void Rebuild()
        {
            if (Volatile.Read(ref _isDisposed) != 0)
            {
                return;
            }

            foreach (var row in Accounts)
            {
                row.Detach();
            }

            Accounts.Clear();
            foreach (var account in _manager.Settings.Accounts)
            {
                Accounts.Add(new AccountRowViewModel(account, _manager, _ => { }));
            }
        }

        if (Dispatcher.UIThread.CheckAccess())
        {
            Rebuild();
        }
        else
        {
            Dispatcher.UIThread.Post(Rebuild);
        }
    }
}