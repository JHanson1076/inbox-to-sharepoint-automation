namespace Inbox2SharePoint.Models;

public class GraphNotificationEnvelope
{
    public List<GraphNotification> Value { get; set; } = new();
}

public class GraphNotification
{
    public string SubscriptionId { get; set; } = string.Empty;
    public string ChangeType { get; set; } = string.Empty;
    public string Resource { get; set; } = string.Empty;
    public string? ClientState { get; set; }
    public string? TenantId { get; set; }
}