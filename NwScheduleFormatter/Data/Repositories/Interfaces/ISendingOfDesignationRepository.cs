using NwScheduleFormatter.Data.Entities;
using NwScheduleFormatter.Data.Enums;

namespace NwScheduleFormatter.Data.Repositories.Interfaces;

/// <summary>
/// Specific interface for operations with SendingOfDesignation.
/// </summary>
public interface ISendingOfDesignationRepository : IRepository<SendingOfDesignation>
{
    /// <summary>
    /// Get not confirmed wamid of the designations.
    /// </summary>
    Task<IEnumerable<string?>> GetPendingConfirmationWamidAsync(int year, int month);

    /// <summary>
    /// Get list by month.
    /// </summary>
    Task<IEnumerable<SendingOfDesignation>> GetMonthListAsync(int year, int month);

    /// <summary>
    /// Gets a sending of designation by its unique reference and name.
    /// </summary>
    Task<SendingOfDesignation?> GetSentDesignationAsync(string reference, string name);

    /// <summary>
    /// Gets all non-canceled sendings.
    /// </summary>
    Task<IEnumerable<SendingOfDesignation>> GetActiveSendingsAsync();

    /// <summary>
    /// Gets all confirmed sendings.
    /// </summary>
    Task<IEnumerable<SendingOfDesignation>> GetConfirmedSendingsAsync();

    /// <summary>
    /// Gets a sending of designation by WhatsApp message ID.
    /// </summary>
    Task<SendingOfDesignation?> GetByWamIdAsync(string wamId);

    /// <summary>
    /// Confirm a designation by ID.
    /// </summary>
    Task ConfirmDesignationByIdAsync(int id, DateTime? confirmationDate, ConfirmationSource confirmationSoruce = ConfirmationSource.Wpf);

    /// <summary>
    /// Confirm a designation by WhatsApp message ID.
    /// </summary>
    Task ConfirmDesignationByWamIdAsync(string wamId, DateTime? confirmationDate, ConfirmationSource confirmationSoruce = ConfirmationSource.WhatsApp);

    /// <summary>
    /// Cancel a designation when the assignee doesn't accept.
    /// </summary>
    Task CancelDesignationAsync(string wamId);
}