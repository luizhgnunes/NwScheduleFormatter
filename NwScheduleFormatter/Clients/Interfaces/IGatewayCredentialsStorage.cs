using NwScheduleFormatter.Clients.Dtos;
using NwScheduleFormatter.Data.Entities;

namespace NwScheduleFormatter.Clients.Interfaces;

/// <summary>
/// Reads the gateway login credentials from local storage.
/// </summary>
public interface IGatewayCredentialsStorage
{
    Task<WhatsAppConfig?> GetCredentialsAsync(CancellationToken cancellationToken = default);
}