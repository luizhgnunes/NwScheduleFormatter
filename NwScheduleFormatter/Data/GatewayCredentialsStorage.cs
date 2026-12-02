using Microsoft.Extensions.DependencyInjection;
using NwScheduleFormatter.Clients.Interfaces;
using NwScheduleFormatter.Data.Entities;
using NwScheduleFormatter.Data.Repositories.Interfaces;

namespace NwScheduleFormatter.Data;

/// <summary>
/// Reads the gateway credentials from tb_whatsapp_config. The password is returned still encrypted.
/// </summary>
public sealed class GatewayCredentialsStorage(IServiceScopeFactory scopeFactory)
    : IGatewayCredentialsStorage
{
    public async Task<WhatsAppConfig?> GetCredentialsAsync(
        CancellationToken cancellationToken = default)
    {
        using var scope = scopeFactory.CreateScope();
        var configRepository = scope.ServiceProvider.GetRequiredService<IWhatsAppConfigRepository>();

        // Assumption: a single configuration row. Adjust to the method your repository exposes.
        var config = (await configRepository.GetAllAsync()).FirstOrDefault();

        if (config is null ||
            string.IsNullOrWhiteSpace(config.GatewayUserName) ||
            string.IsNullOrWhiteSpace(config.GatewayUserPassword))
        {
            return null;
        }

        return new WhatsAppConfig 
        {
            GatewayUserName = config.GatewayUserName, 
            GatewayUserPassword = config.GatewayUserPassword
        };
    }
}