using Microsoft.EntityFrameworkCore;
using NwScheduleFormatter.Data.Entities;
using NwScheduleFormatter.Data.Enums;
using NwScheduleFormatter.Data.Repositories.Interfaces;

namespace NwScheduleFormatter.Data.Repositories;

/// <summary>
/// Specific repository implementation for SendingOfDesignation.
/// </summary>
public class SendingOfDesignationRepository : Repository<SendingOfDesignation>, ISendingOfDesignationRepository
{
    public SendingOfDesignationRepository(NwScheduleFormatterDbContext context)
        : base(context)
    {
    }

    public async Task<IEnumerable<string?>> GetPendingConfirmationWamidAsync(int year, int month)
    {
        return await _dbSet.Where(x => x.DesignationDate.Year == year && x.DesignationDate.Month == month && !string.IsNullOrWhiteSpace(x.WamId) && !x.IsConfirmed && !x.IsCanceled)
            .Select(x => x.WamId).ToListAsync();
    }

    public async Task<IEnumerable<SendingOfDesignation>> GetMonthListAsync(int year, int month)
    {
        return await _dbSet.Where(x => x.DesignationDate.Year == year && x.DesignationDate.Month == month).ToListAsync();
    }

    public async Task<SendingOfDesignation?> GetSentDesignationAsync(string reference, string name)
    {
        ArgumentNullException.ThrowIfNullOrEmpty(reference);
        return await _dbSet.FirstOrDefaultAsync(x => x.Reference == reference && x.DesignatedName == name);
    }

    public async Task<IEnumerable<SendingOfDesignation>> GetActiveSendingsAsync()
    {
        return await _dbSet.Where(x => !x.IsCanceled).ToListAsync();
    }

    public async Task<IEnumerable<SendingOfDesignation>> GetConfirmedSendingsAsync()
    {
        return await _dbSet.Where(x => x.IsConfirmed).ToListAsync();
    }

    public async Task<SendingOfDesignation?> GetByWamIdAsync(string wamId)
    {
        return await _dbSet.FirstOrDefaultAsync(x => x.WamId == wamId);
    }

    public async Task ConfirmDesignationByIdAsync(int id, DateTime? confirmationDate, ConfirmationSource confirmationSoruce = ConfirmationSource.Wpf)
    {
        var sendingOfDesignation = await GetByIdAsync(id);
        if (sendingOfDesignation != null)
        {
            sendingOfDesignation.IsConfirmed = true;
            sendingOfDesignation.ConfirmationDate = confirmationDate?.ToUniversalTime();
            sendingOfDesignation.ConfirmationSource = confirmationSoruce;
            await UpdateAsync(sendingOfDesignation);
        }
    }

    public async Task ConfirmDesignationByWamIdAsync(string wamId, DateTime? confirmationDate, ConfirmationSource confirmationSoruce = ConfirmationSource.WhatsApp)
    {
        var sendingOfDesignation = await GetByWamIdAsync(wamId);
        if (sendingOfDesignation != null)
        {
            sendingOfDesignation.IsConfirmed = true;
            sendingOfDesignation.ConfirmationDate = confirmationDate?.ToUniversalTime();
            sendingOfDesignation.ConfirmationSource = confirmationSoruce;
            await UpdateAsync(sendingOfDesignation);
        }
    }

    public async Task CancelDesignationAsync(string wamId)
    {
        var sendingOfDesignation = await GetByWamIdAsync(wamId);
        if (sendingOfDesignation != null)
        {
            sendingOfDesignation.IsCanceled = true;
            await UpdateAsync(sendingOfDesignation);
        }
    }
}