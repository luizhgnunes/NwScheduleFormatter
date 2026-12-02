using System.Net;

namespace NwScheduleFormatter.Clients;

/// <summary>
/// Raised when the gateway API returns a non-success HTTP status code.
/// </summary>
public sealed class GatewayApiException : Exception
{
    public GatewayApiException(HttpStatusCode statusCode, string route)
        : base($"The gateway API returned {(int)statusCode} ({statusCode}) for '{route}'.")
    {
        StatusCode = statusCode;
        Route = route;
    }

    public HttpStatusCode StatusCode { get; }

    public string Route { get; }
}