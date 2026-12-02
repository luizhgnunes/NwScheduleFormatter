using System.Text;
using System.Text.Json;
using NwScheduleFormatter.Clients.Interfaces;

namespace NwScheduleFormatter.Clients;

/// <summary>
/// Supplies the gateway JWT. Logs in with the stored credentials, caches the token
/// in memory, and logs in again when the token is close to expiring or was invalidated.
/// Register as a singleton so the cache is shared.
/// </summary>
public sealed class GatewayTokenProvider : IGatewayTokenProvider, IDisposable
{
    // Renew this long before the real expiration.
    private static readonly TimeSpan RenewalMargin = TimeSpan.FromMinutes(5);

    private readonly IGatewayCredentialsStorage _credentialsStorage;
    private readonly IGatewayAuthClient _authClient;
    private readonly SemaphoreSlim _loginLock = new(1, 1);

    private volatile string? _cachedToken;
    private DateTimeOffset _cachedExpiration = DateTimeOffset.MinValue;

    public GatewayTokenProvider(
        IGatewayCredentialsStorage credentialsStorage,
        IGatewayAuthClient authClient)
    {
        _credentialsStorage = credentialsStorage ?? throw new ArgumentNullException(nameof(credentialsStorage));
        _authClient = authClient ?? throw new ArgumentNullException(nameof(authClient));
    }

    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default)
    {
        if (IsCachedTokenUsable())
        {
            return _cachedToken!;
        }

        await _loginLock.WaitAsync(cancellationToken);
        try
        {
            // Another caller may have logged in while this one was waiting.
            if (IsCachedTokenUsable())
            {
                return _cachedToken!;
            }

            return await LoginAsync(cancellationToken);
        }
        finally
        {
            _loginLock.Release();
        }
    }

    public void Invalidate() => _cachedToken = null;

    private async Task<string> LoginAsync(CancellationToken cancellationToken)
    {
        var stored = await _credentialsStorage.GetCredentialsAsync(cancellationToken)
            ?? throw new InvalidOperationException("No gateway credentials are stored.");

        var password = AesSecretProtector.Decrypt(stored.GatewayUserPassword)
            ?? throw new InvalidOperationException("The stored gateway password could not be decrypted.");

        var token = await _authClient.LoginAsync(stored.GatewayUserName, password, cancellationToken);

        var expiration = ReadExpiration(token);

        if (expiration <= DateTimeOffset.UtcNow)
        {
            throw new InvalidOperationException(
                $"The gateway returned a token that is already expired ({expiration:u}).");
        }

        // Set the expiration before the token, so a reader that sees the token also sees its expiration.
        _cachedExpiration = expiration;
        _cachedToken = token;

        return token;
    }

    private bool IsCachedTokenUsable()
    {
        var token = _cachedToken;
        return token is not null && DateTimeOffset.UtcNow < _cachedExpiration - RenewalMargin;
    }

    /// <summary>
    /// Reads the "exp" claim from the JWT payload. The signature is not validated here;
    /// the gateway validates it on every request.
    /// </summary>
    private static DateTimeOffset ReadExpiration(string jwt)
    {
        var parts = jwt.Split('.');

        if (parts.Length != 3)
        {
            throw new FormatException("The gateway token is not a valid JWT.");
        }

        var payloadJson = Encoding.UTF8.GetString(DecodeBase64Url(parts[1]));

        using var document = JsonDocument.Parse(payloadJson);

        if (!document.RootElement.TryGetProperty("exp", out var expElement) ||
            !expElement.TryGetInt64(out var expSeconds))
        {
            throw new FormatException("The gateway token has no valid 'exp' claim.");
        }

        return DateTimeOffset.FromUnixTimeSeconds(expSeconds);
    }

    private static byte[] DecodeBase64Url(string value)
    {
        var base64 = value.Replace('-', '+').Replace('_', '/');

        base64 = (base64.Length % 4) switch
        {
            2 => base64 + "==",
            3 => base64 + "=",
            _ => base64
        };

        return Convert.FromBase64String(base64);
    }

    public void Dispose() => _loginLock.Dispose();
}