using NwScheduleFormatter.Clients.Dtos;

namespace NwScheduleFormatter.Clients.Interfaces;

/// <summary>
/// Client for the SystemRuler WhatsApp Gateway API.
/// Performs HTTP calls only; it does not access the local database.
/// </summary>
public interface IGatewayApiClient
{
    /// <summary>
    /// Gets the received messages by wamids.
    /// </summary>
    /// <exception cref="GatewayApiException">The API returned a non-success status code.</exception>
    Task<IReadOnlyList<ReceivedMessageDto>> GetReceivedMessagesAsync(IEnumerable<string?>? wamids, CancellationToken cancellationToken = default);
}