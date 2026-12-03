using System.ComponentModel;

namespace NwScheduleFormatter.Data.Enums;

/// <summary>
/// Represents the source of a designation sending confirmation.
/// </summary>
public enum ConfirmationSource : byte
{
    /// <summary>
    /// Not yet confirmed.
    /// </summary>
    [Description("Não Confirmado")]
    NotConfirmed = 0,

    /// <summary>
    /// Confirmed via WhatsApp.
    /// </summary>
    [Description("WhatsApp")]
    WhatsApp = 1,

    /// <summary>
    /// Confirmed via WPF application.
    /// </summary>
    [Description("Aplicativo WPF")]
    Wpf = 2
}
