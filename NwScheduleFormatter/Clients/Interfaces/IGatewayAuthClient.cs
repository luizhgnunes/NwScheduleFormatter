namespace NwScheduleFormatter.Clients.Interfaces;

/// <summary>
/// Calls the gateway login endpoint and returns the JWT.
/// </summary>
public interface IGatewayAuthClient
{
    Task<string> LoginAsync(string userName, string password, CancellationToken cancellationToken = default);
}