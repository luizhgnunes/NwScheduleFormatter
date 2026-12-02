namespace NwScheduleFormatter.Data.Entities;

/// <summary>
/// Represents the WhatsApp configuration settings.
/// Mapped from the tb_whatsapp_config table.
/// </summary>
public class WhatsAppConfig
{
    /// <summary>
    /// Unique identifier.
    /// </summary>
    public int Id { get; set; }

    /// <summary>
    /// Encrypted whatsApp API access token.
    /// </summary>
    public string? AccessToken { get; set; }

    /// <summary>
    /// WhatsApp phone number ID.
    /// </summary>
    public string? PhoneNumberId { get; set; }

    /// <summary>
    /// Gateway API base URL.
    /// </summary>
    public string? GatewayBaseUrl { get; set; }

    /// <summary>
    /// Gateway user name.
    /// </summary>
    public string? GatewayUserName { get; set; }

    /// <summary>
    /// Encrypted gateway user password hash.
    /// </summary>
    public string? GatewayUserPassword { get; set; }
}
