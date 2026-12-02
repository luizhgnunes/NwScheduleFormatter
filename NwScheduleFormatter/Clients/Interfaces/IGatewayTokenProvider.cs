namespace NwScheduleFormatter.Clients.Interfaces;

/// <summary>
/// Supplies the JWT used to authenticate against the gateway API.
/// </summary>
public interface IGatewayTokenProvider
{
    Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// Discards the cached token so the next call logs in again.
    /// </summary>
    void Invalidate();
}