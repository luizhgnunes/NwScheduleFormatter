using NwScheduleFormatter.Clients.Dtos;
using NwScheduleFormatter.Clients.Interfaces;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;

namespace NwScheduleFormatter.Clients;

/// <summary>
/// Typed HTTP client for the WhatsApp Gateway API.
/// Registered through <c>AddHttpClient</c>, so the <see cref="HttpClient"/> is managed by the factory.
/// </summary>
public sealed class GatewayApiClient : IGatewayApiClient
{
    private const string OriginalWamidMessagesRoute = "/api/messages/by-original-wamid";

    private static readonly JsonSerializerOptions JsonOptions =
        new(JsonSerializerDefaults.Web);

    private readonly HttpClient _httpClient;
    private readonly IGatewayTokenProvider _tokenProvider;

    public GatewayApiClient(HttpClient httpClient, IGatewayTokenProvider tokenProvider)
    {
        _httpClient = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
        _tokenProvider = tokenProvider ?? throw new ArgumentNullException(nameof(tokenProvider));
    }

    public async Task<IReadOnlyList<ReceivedMessageDto>> GetReceivedMessagesAsync(IEnumerable<string?>? wamids, CancellationToken cancellationToken = default)
    {
        if ((wamids?.Count() ?? 0) == 0)
            throw new ArgumentException("At least 1 wamid is required.");

        var receivedMessages = new List<ReceivedMessageDto>();

        foreach (var wamid in wamids)
        {
            var route = $"{OriginalWamidMessagesRoute}/{wamid}";
            using var request = new HttpRequestMessage(HttpMethod.Get, route);
            var accessToken = await _tokenProvider.GetAccessTokenAsync(cancellationToken);
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            using var response = await _httpClient.SendAsync(request, cancellationToken);
            if (!response.IsSuccessStatusCode)
            {
                // The response body is not included: it may contain data that should not reach logs or UI.
                throw new GatewayApiException(response.StatusCode, route);
            }
            var receivedMessagesArray = await response.Content.ReadFromJsonAsync<ReceivedMessageDto[]>(
                JsonOptions,
                cancellationToken);
            if (receivedMessagesArray?.Length > 0)
                receivedMessages.Add(receivedMessagesArray[0]);
        }

        return receivedMessages;

    }
}