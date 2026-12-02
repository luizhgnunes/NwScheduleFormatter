using NwScheduleFormatter.Clients.Interfaces;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;

namespace NwScheduleFormatter.Clients;

/// <summary>
/// Adds the gateway JWT to each request. If the API responds 401, the cached token
/// is discarded and the request is sent once more with a new login.
/// </summary>
public sealed class GatewayAuthHandler(IGatewayTokenProvider tokenProvider) : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(
        HttpRequestMessage request,
        CancellationToken cancellationToken)
    {
        request.Headers.Authorization = await CreateAuthorizationAsync(cancellationToken);

        var response = await base.SendAsync(request, cancellationToken);

        if (response.StatusCode != HttpStatusCode.Unauthorized)
        {
            return response;
        }

        response.Dispose();
        tokenProvider.Invalidate();

        // The retry is a copy, because an HttpRequestMessage should not be sent twice.
        // The gateway uses only GET requests without a body, so the content is not copied.
        using var retry = CloneWithoutContent(request);
        retry.Headers.Authorization = await CreateAuthorizationAsync(cancellationToken);

        return await base.SendAsync(retry, cancellationToken);
    }

    private async Task<AuthenticationHeaderValue> CreateAuthorizationAsync(CancellationToken cancellationToken) =>
        new("Bearer", await tokenProvider.GetAccessTokenAsync(cancellationToken));

    private static HttpRequestMessage CloneWithoutContent(HttpRequestMessage original)
    {
        var clone = new HttpRequestMessage(original.Method, original.RequestUri)
        {
            Version = original.Version
        };

        foreach (var header in original.Headers)
        {
            clone.Headers.TryAddWithoutValidation(header.Key, header.Value);
        }

        return clone;
    }
}