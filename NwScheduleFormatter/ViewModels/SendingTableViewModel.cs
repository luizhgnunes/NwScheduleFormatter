using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NwScheduleFormatter.Data.Enums;
using NwScheduleFormatter.Data.Repositories.Interfaces;
using NwScheduleFormatter.Services.Interfaces;
using System.Collections.ObjectModel;

namespace NwScheduleFormatter.ViewModels;

public sealed partial class SendingTableViewModel : ObservableObject
{
    private readonly ISendingOfDesignationRepository _sendingRepository;
    private readonly IWhatsAppMessagingService _messagingService;
    private readonly Func<string, bool> _confirmRemoval;

    private IReadOnlyList<SendingRowViewModel> _selectedRows = [];

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    [ObservableProperty]
    private bool _isBusy;

    public SendingTableViewModel(
        ISendingOfDesignationRepository sendingRepository,
        IWhatsAppMessagingService messagingService,
        Func<string, bool> confirmRemoval)
    {
        _sendingRepository = sendingRepository;
        _messagingService = messagingService;
        _confirmRemoval = confirmRemoval;

        ConfirmCommand = new AsyncRelayCommand(ConfirmSelectedAsync, CanActOnSelection);
        SendCommand = new AsyncRelayCommand(SendSelectedAsync, CanActOnSelection);
        RemoveCommand = new AsyncRelayCommand(RemoveSelectedAsync, CanActOnSelection);
    }

    public ObservableCollection<SendingRowViewModel> Rows { get; } = [];

    public IAsyncRelayCommand ConfirmCommand { get; }

    public IAsyncRelayCommand SendCommand { get; }

    public IAsyncRelayCommand RemoveCommand { get; }

    partial void OnIsBusyChanged(bool value) => NotifyCommands();

    public async Task LoadAsync()
    {
        //IsBusy = true;
        //try
        //{
        //    var sendings = await _sendingRepository.GetActiveSendingsAsync();

        //    Rows.Clear();
        //    foreach (var sending in sendings.OrderBy(s => s.DesignationDate).ThenBy(s => s.Reference))
        //    {
        //        Rows.Add(new SendingRowViewModel(sending));
        //    }

        //    StatusMessage = $"{Rows.Count} item(s) loaded.";
        //}
        //catch (Exception ex)
        //{
        //    StatusMessage = $"Failed to load items: {ex.Message}";
        //}
        //finally
        //{
        //    IsBusy = false;
        //}
    }

    public void UpdateSelection(IReadOnlyList<SendingRowViewModel> selectedRows)
    {
        _selectedRows = selectedRows;
        NotifyCommands();
    }

    private async Task ConfirmSelectedAsync()
    {
        IsBusy = true;
        try
        {
            var now = DateTime.UtcNow;
            var skipped = 0;

            foreach (var row in _selectedRows)
            {
                var sending = row.Sending;

                // Skip if already confirmed
                if (sending.ConfirmationDate != null)
                {
                    skipped++;
                    continue;
                }

                await _sendingRepository.ConfirmDesignationByIdAsync(sending.Id, now, ConfirmationSource.Wpf);
                row.Refresh();
            }

            var confirmed = _selectedRows.Count - skipped;
            if (skipped > 0)
                StatusMessage = $"{confirmed} item(s) confirmed. {skipped} already confirmed.";
            else
                StatusMessage = $"{confirmed} item(s) confirmed.";
        }
        catch (Exception ex)
        {
            StatusMessage = $"Failed to confirm items: {ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    private async Task SendSelectedAsync()
    {
        //IsBusy = true;

        //var sent = 0;
        //var failed = 0;
        //var skipped = 0;

        //try
        //{
        //    // Sequential on purpose: keeps error attribution per item and respects API rate limits.
        //    foreach (var row in _selectedRows)
        //    {
        //        var sending = row.Sending;

        //        // Already sent (has a WhatsApp message ID): do not send it twice.
        //        if (!string.IsNullOrWhiteSpace(sending.WamId))
        //        {
        //            skipped++;
        //            continue;
        //        }

        //        try
        //        {
        //            sending.WamId = await _messagingService.SendDesignationAsync(sending);
        //            sending.SendDate = DateTime.Now;
        //            sending.SendingError = null;
        //            sent++;
        //        }
        //        catch (Exception ex)
        //        {
        //            sending.SendingError = ex.Message;
        //            failed++;
        //        }

        //        await _sendingRepository.UpdateAsync(sending);
        //        row.Refresh();
        //    }

        //    StatusMessage = $"Sent: {sent}. Failed: {failed}. Skipped: {skipped}.";
        //}
        //finally
        //{
        //    IsBusy = false;
        //}
    }

    private async Task RemoveSelectedAsync()
    {
        //var rows = _selectedRows.ToList();

        //if (!_confirmRemoval($"Remove {rows.Count} selected item(s)?"))
        //{
        //    return;
        //}

        //IsBusy = true;
        //try
        //{
        //    foreach (var row in rows)
        //    {
        //        // Soft delete: keeps history, consistent with the IsCanceled flag.
        //        row.Sending.IsCanceled = true;
        //        await _sendingRepository.UpdateAsync(row.Sending);
        //        Rows.Remove(row);
        //    }

        //    StatusMessage = $"{rows.Count} item(s) removed.";
        //}
        //catch (Exception ex)
        //{
        //    StatusMessage = $"Failed to remove items: {ex.Message}";
        //}
        //finally
        //{
        //    IsBusy = false;
        //}
    }

    private bool CanActOnSelection() => !IsBusy && _selectedRows.Count > 0;

    private void NotifyCommands()
    {
        ConfirmCommand.NotifyCanExecuteChanged();
        SendCommand.NotifyCanExecuteChanged();
        RemoveCommand.NotifyCanExecuteChanged();
    }
}