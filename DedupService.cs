namespace Inbox2SharePoint.Services;

public class DedupService
{
    public Task<bool> HasProcessedMessageAsync(string graphMessageId)
    {
        // TODO query DB
        return Task.FromResult(false);
    }
}