using NwScheduleFormatter.Configuration;
using NwScheduleFormatter.Data.Entities;
using NwScheduleFormatter.Data.Enums;
using NwScheduleFormatter.Data.Repositories.Interfaces;
using NwScheduleFormatter.Models;
using NwScheduleFormatter.Services.Interfaces;

namespace NwScheduleFormatter.Services;

public class WhatsAppMessagingService : IWhatsAppMessagingService
{
    private const string NEW_DESIGNATION_TEMPLATE_NAME = "nova_designacao";

    private readonly IWhatsappService _whatsappService;
    private readonly IDesignationContactRepository _designationContactRepository;
    private readonly ISendingOfDesignationRepository _sendingOfDesignationRepository;

    public WhatsAppMessagingService(IWhatsappService whatsappService, IDesignationContactRepository designationContactRepository, ISendingOfDesignationRepository sendingOfDesignationRepository)
    {
        _whatsappService = whatsappService;
        _designationContactRepository = designationContactRepository;
        _sendingOfDesignationRepository = sendingOfDesignationRepository;
    }

    public async Task SendConfirmationRequestsAsync(List<Meeting> meetings)
    {
        var activeContacts = await _designationContactRepository.GetActiveContactsAsync();
        foreach (var meeting in meetings)
        {
            if (!string.IsNullOrWhiteSpace(meeting.TreasuresFromGodsWord.BibleReading.ReaderName))
                await SendMessageAndSaveAsync(activeContacts, 3, meeting.MondayDate, meeting.TreasuresFromGodsWord.BibleReading.Location, meeting.TreasuresFromGodsWord.BibleReading.ReaderName);
            
            if (!string.IsNullOrWhiteSpace(meeting.Apply1.Speaker))
                await SendMessageAndSaveAsync(activeContacts, 4, meeting.MondayDate, meeting.Apply1.Location, meeting.Apply1.Speaker, meeting.Apply1.Assistant);
            
            if (!string.IsNullOrWhiteSpace(meeting.Apply2.Speaker))
                await SendMessageAndSaveAsync(activeContacts, 5, meeting.MondayDate, meeting.Apply2.Location, meeting.Apply2.Speaker, meeting.Apply2.Assistant);

            if (!string.IsNullOrWhiteSpace(meeting.Apply3.Speaker))
                await SendMessageAndSaveAsync(activeContacts, 6, meeting.MondayDate, meeting.Apply3.Location, meeting.Apply3.Speaker, meeting.Apply3.Assistant);

            if (!string.IsNullOrWhiteSpace(meeting.Apply4.Speaker))
                await SendMessageAndSaveAsync(activeContacts, 7, meeting.MondayDate, meeting.Apply4.Location, meeting.Apply4.Speaker, meeting.Apply4.Assistant);
        }
    }

    private async Task SendMessageAndSaveAsync(IEnumerable<DesignationContact> activeContacts, int partNumber, DateOnly mondayDate, Location location, string speakerName, string? assistant = null)
    {
        var reference = $"{mondayDate.ToString("yyyyMMdd")}-{partNumber}";
        var designationDate = App.SuperintendentVisitSchedule.IsSuperintendentVisit(mondayDate) ? mondayDate.AddDays(1) : mondayDate.AddDays((int)ApplicationSettings.MeetingDay);
        var designation = await _sendingOfDesignationRepository.GetSentDesignationAsync(reference, speakerName);
        if (!string.IsNullOrWhiteSpace(designation?.WamId))
            return;
        
        var contact = activeContacts.FirstOrDefault(x => x.Name.Equals(speakerName, StringComparison.OrdinalIgnoreCase));
        assistant = string.IsNullOrWhiteSpace(assistant) ? "N/A" : assistant;
        var wamid = await SendMessageToContactAsync(contact, speakerName, assistant, designationDate, partNumber.ToString(), location.GetDescription());
        if ((designation?.Id ?? 0) > 0)
            await _sendingOfDesignationRepository.DeleteAsync(designation.Id);
        await SaveSendingOfDesignationAsync(reference, partNumber, speakerName, designationDate, location, wamid);
    }

    private async Task<string?> SendMessageToContactAsync(DesignationContact contact, string speakerName, string assistantName, DateOnly designationDate, string partNumber, string location)
    {
        if (contact != null && !string.IsNullOrWhiteSpace(contact.WhatsAppNumber))
        {
            return await _whatsappService.SendTemplateMessageWithParametersAsync(
                contact.WhatsAppNumber,
                NEW_DESIGNATION_TEMPLATE_NAME,
                [speakerName, assistantName, designationDate.ToString("dd/MM/yyyy"), partNumber, location]);
        }
        return null;
    }

    private async Task SaveSendingOfDesignationAsync(string reference, int partNumber, string speakerName, DateOnly designationDate, Location location, string wamId)
    {
        var sending = new SendingOfDesignation
        {
            Reference = reference,
            DesignatedName = speakerName,
            PartNumber = partNumber,
            DesignationDate = designationDate.ToDateTime(TimeOnly.MinValue),
            Location = location,
            CreationDate = DateTime.UtcNow,
            IsCanceled = false,
            WamId = wamId,
            SendDate = string.IsNullOrWhiteSpace(wamId) ? (DateTime?)null : DateTime.UtcNow,
            IsConfirmed = false,
            ConfirmationDate = null
        };

        await _sendingOfDesignationRepository.AddAsync(sending);
    }
}