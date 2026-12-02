using NwScheduleFormatter.Clients.Dtos;
using NwScheduleFormatter.Clients.Interfaces;
using System.Net.Http;
using System.Net.Http.Json;
using System.Text.Json;

namespace NwScheduleFormatter.Clients;

/// <summary>
/// Calls the gateway login endpoint. Use a client without the auth handler,
/// otherwise the login request would try to obtain a token for itself.
/// </summary>
public sealed class GatewayAuthClient(HttpClient httpClient) : IGatewayAuthClient
{
    private string LoginRoute = $"api/auth/login";

    private static readonly JsonSerializerOptions JsonOptions =
        new(JsonSerializerDefaults.Web);

    public async Task<string> LoginAsync(
        string userName,
        string password,
        CancellationToken cancellationToken = default)
    {
        using var response = await httpClient.PostAsJsonAsync(
            LoginRoute,
            new LoginRequest(userName, password),
            JsonOptions,
            cancellationToken);

        if (!response.IsSuccessStatusCode)
        {
            // The body is not included: it must not reach logs or the UI.
            throw new GatewayApiException(response.StatusCode, LoginRoute);
        }

        var body = await response.Content.ReadFromJsonAsync<LoginResponse>(JsonOptions, cancellationToken);

        if (body is null || string.IsNullOrWhiteSpace(body.AccessToken))
        {
            throw new InvalidOperationException("The gateway login response did not contain an access token.");
        }

        return body.AccessToken;
    }
}