using NwScheduleFormatter.Clients.Interfaces;
using NwScheduleFormatter.Data.Repositories.Interfaces;
using NwScheduleFormatter.ViewModels;
using System.Windows;
using System.Windows.Controls;

namespace NwScheduleFormatter;

public partial class SendingTableWindow : Window
{
    private readonly MainWindow _mainWindow;
    private readonly SendingTableViewModel _viewModel;
    private readonly IGatewayApiClient _gatewayApiClient;
    private readonly ISendingOfDesignationRepository _sendingOfDesignationRepository;

    public SendingTableWindow(MainWindow mainWindow, SendingTableViewModel viewModel, IGatewayApiClient gatewayApiClient, ISendingOfDesignationRepository sendingOfDesignationRepository)
    {
        InitializeComponent();

        _mainWindow = mainWindow;
        _viewModel = viewModel;
        _gatewayApiClient = gatewayApiClient;
        _sendingOfDesignationRepository = sendingOfDesignationRepository;
        DataContext = _viewModel;

        Loaded += Window_Loaded;
    }

    private async void Window_Loaded(object sender, RoutedEventArgs e)
    {
        await _viewModel.LoadAsync();
        await UpdateConfirmedDesignationsAsync();
        await LoadSendingTableAsync();
    }

    private void SendingDataGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        _viewModel.UpdateSelection(
            _viewModel.Rows.Where(row => row.IsSelected).ToList());
    }

    private async Task UpdateConfirmedDesignationsAsync()
    {
        var pendingConfirmarionWamIds = await _sendingOfDesignationRepository.GetPendingConfirmationWamidAsync((int)_mainWindow.YearComboBox.SelectedItem, (int)_mainWindow.MonthComboBox.SelectedItem);
        if (pendingConfirmarionWamIds == null || !pendingConfirmarionWamIds.Any())
            return;

        var receivedMessages = await _gatewayApiClient.GetReceivedMessagesAsync(pendingConfirmarionWamIds);
        foreach (var message in receivedMessages)
        {
            if (message.RmMessageContent?.Equals("SIM", StringComparison.OrdinalIgnoreCase) ?? false)
                await _sendingOfDesignationRepository.ConfirmDesignationAsync(message.RmOriginalWamid, message.RmReplyDate);
            if (message.RmMessageContent?.Equals("NÂO", StringComparison.OrdinalIgnoreCase) ?? false)
                await _sendingOfDesignationRepository.CancelDesignationAsync(message.RmOriginalWamid);
        }
    }

    private async Task LoadSendingTableAsync()
    {
        var sendingTable = await _sendingOfDesignationRepository.GetMonthListAsync((int)_mainWindow.YearComboBox.SelectedItem, (int)_mainWindow.MonthComboBox.SelectedItem);

        _viewModel.Rows.Clear();
        foreach (var row in sendingTable.OrderBy(s => s.DesignationDate).ThenBy(s => s.Reference))
        {
            var viewModelRow = new SendingRowViewModel(row);
            viewModelRow.PropertyChanged += (s, e) =>
            {
                if (e.PropertyName == nameof(SendingRowViewModel.IsSelected))
                {
                    SendingDataGrid_SelectionChanged(null, null);
                }
            };
            _viewModel.Rows.Add(viewModelRow);
        }
    }

}