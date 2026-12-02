using CommunityToolkit.Mvvm.ComponentModel;
using NwScheduleFormatter.Data.Entities;

namespace NwScheduleFormatter.ViewModels;

/// <summary>
/// Presentation wrapper around a <see cref="SendingOfDesignation"/> row.
/// </summary>
public sealed partial class SendingRowViewModel : ObservableObject
{
    // Location is not persisted; this matches the text used in the WhatsApp message.
    public const string DefaultLocation = "Salão Principal";

    public SendingRowViewModel(SendingOfDesignation sending)
    {
        Sending = sending;
    }

    public SendingOfDesignation Sending { get; }

    [ObservableProperty]
    private bool _isSelected;

    public string Reference => Sending.Reference;

    public DateTime DesignationDate => Sending.DesignationDate;

    public string Name => Sending.DesignatedName ?? string.Empty;

    public int PartNumber => Sending.PartNumber;

    public string Location => DefaultLocation;

    public DateTime? SendDate => Sending.SendDate;

    public DateTime? ConfirmedDate => Sending.ConfirmationDate;

    public string CanceledText => Sending.IsCanceled ? "Sim" : "Não";

    public string SendingErrorText =>
        string.IsNullOrWhiteSpace(Sending.SendingError) ? "": Sending.SendingError;

    /// <summary>
    /// Raises change notifications for every bound property after the entity changes.
    /// </summary>
    public void Refresh() => OnPropertyChanged(string.Empty);
}