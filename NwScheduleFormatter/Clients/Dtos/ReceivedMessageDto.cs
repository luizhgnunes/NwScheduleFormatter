using System;
using System.Collections.Generic;
using System.Text;

namespace NwScheduleFormatter.Clients.Dtos;

public sealed class ReceivedMessageDto
{
    /// <summary>Primary key.</summary>
    public long RmId { get; set; }

    /// <summary>Phone number that sent the reply (the WhatsApp end user).</summary>
    public string RmSenderPhone { get; set; } = string.Empty;

    /// <summary>Phone number that received the reply (the business number).</summary>
    public string RmRecipientPhone { get; set; } = string.Empty;

    /// <summary>Original message ID being replied to (Meta context.id). Null when the message is not a reply.</summary>
    public string? RmOriginalWamid { get; set; }

    /// <summary>Unique ID of the incoming reply message. Also guarantees webhook idempotency.</summary>
    public string RmReplyWamid { get; set; } = string.Empty;

    /// <summary>Context ID linking the reply to the original message. Currently mirrors Meta context.id.</summary>
    public string? RmContextId { get; set; }

    /// <summary>Text content of the message (button title or body text).</summary>
    public string? RmMessageContent { get; set; }

    /// <summary>Interactive button/list reply option ID (e.g. "SIM", "NAO").</summary>
    public string? RmOptionId { get; set; }

    /// <summary>Reply timestamp as reported by Meta (UTC).</summary>
    public DateTime? RmReplyDate { get; set; }

    /// <summary>Row creation timestamp, set by the database as UTC_TIMESTAMP(6).</summary>
    public DateTime RmCreationDate { get; set; }
}