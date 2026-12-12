using NwScheduleFormatter.Clients.Interfaces;
using NwScheduleFormatter.Data.Repositories.Interfaces;
using NwScheduleFormatter.ViewModels;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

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

    private void UpdateSelectionFromCheckboxes()
    {
        _viewModel.UpdateSelection(
            _viewModel.Rows.Where(row => row.IsSelected).ToList());
    }

    private void SendingDataGrid_PreviewMouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
    {
        var row = FindVisualParent<DataGridRow>(e.OriginalSource as DependencyObject);
        if (row == null)
            return;

        // Check if the click is on the checkbox cell (first column)
        var cell = FindVisualParent<DataGridCell>(e.OriginalSource as DependencyObject);
        if (cell == null || cell.Column != SendingDataGrid.Columns[0])
            return;

        var checkBox = FindVisualChild<CheckBox>(row);
        if (checkBox != null)
        {
            var dataContext = row.DataContext as SendingRowViewModel;
            if (dataContext != null)
            {
                dataContext.IsSelected = !dataContext.IsSelected;
                e.Handled = true;
            }
        }
    }

    private static T FindVisualParent<T>(DependencyObject child) where T : DependencyObject
    {
        DependencyObject parent = VisualTreeHelper.GetParent(child);
        while (parent != null)
        {
            if (parent is T)
                return (T)parent;
            parent = VisualTreeHelper.GetParent(parent);
        }
        return null;
    }

    private static T FindVisualChild<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            DependencyObject child = VisualTreeHelper.GetChild(parent, i);
            if (child is T)
                return (T)child;

            T result = FindVisualChild<T>(child);
            if (result != null)
                return result;
        }
        return null;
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
                await _sendingOfDesignationRepository.ConfirmDesignationByWamIdAsync(message.RmOriginalWamid, message.RmReplyDate);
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
                    UpdateSelectionFromCheckboxes();
                }
            };
            _viewModel.Rows.Add(viewModelRow);
        }
    }

}