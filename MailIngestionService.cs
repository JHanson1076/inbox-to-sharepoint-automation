using System.Net.Http.Headers;
using System.Text.Json;
using Inbox2SharePoint.Models;

namespace Inbox2SharePoint.Services;

public class MailIngestionService
{
    private readonly ILogger<MailIngestionService> _logger;
    private readonly DedupService _dedupService;
    private readonly AttachmentService _attachmentService;
    private readonly GraphAuthService _graphAuthService;
    private readonly IHttpClientFactory _httpClientFactory;

    public MailIngestionService(
        ILogger<MailIngestionService> logger,
        DedupService dedupService,
        AttachmentService attachmentService,
        GraphAuthService graphAuthService,
        IHttpClientFactory httpClientFactory)
    {
        _logger = logger;
        _dedupService = dedupService;
        _attachmentService = attachmentService;
        _graphAuthService = graphAuthService;
        _httpClientFactory = httpClientFactory;
    }

    public async Task ProcessNotificationAsync(GraphNotification notification)
    {
        // Resource format from Graph: "Users/{userId}/Messages/{messageId}"
        var segments = notification.Resource.Split('/');
        if (segments.Length < 4)
        {
            _logger.LogWarning("Unexpected resource format, skipping: {Resource}", notification.Resource);
            return;
        }
        var messageId = segments[3];

        // Graph can deliver the same notification more than once — skip if already handled
        if (await _dedupService.HasProcessedMessageAsync(messageId))
        {
            _logger.LogInformation("Skipping duplicate notification for message {MessageId}", messageId);
            return;
        }

        // Fetch full message details including attachments from Graph
        var token = await _graphAuthService.GetAccessTokenAsync();
        var client = _httpClientFactory.CreateClient();
        client.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", token);

        var response = await client.GetAsync(
            $"https://graph.microsoft.com/v1.0/{notification.Resource}?$expand=attachments");

        if (!response.IsSuccessStatusCode)
        {
            _logger.LogError("Graph returned {Status} for message {MessageId}",
                response.StatusCode, messageId);
            return;
        }

        var json = await response.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        _logger.LogInformation("Fetched message {MessageId} successfully", messageId);

        var userId = segments[1];

if (!root.GetProperty("hasAttachments").GetBoolean())
{
    _logger.LogInformation("Message {MessageId} has no attachments, skipping", messageId);
    return;
}

// Validate sender is on the configured allow-list before touching attachments
var senderEmail = root
    .GetProperty("sender")
    .GetProperty("emailAddress")
    .GetProperty("address")
    .GetString();

// TODO: pull allowed senders from config (IConfiguration) and check against senderEmail
// For now, log and proceed — replace with real allow-list check before production use
_logger.LogInformation("Processing attachments from sender {Sender}", senderEmail);

await _attachmentService.ProcessMessageAttachmentsAsync(userId, messageId);

// TODO: Mark as processed in dedup table to prevent reprocessing on duplicate notifications
// await _dedupService.MarkProcessedAsync(messageId);

// TODO: Write audit record to DB — messageId, sender, timestamp, attachment count
_logger.LogInformation("Completed processing message {MessageId}", messageId);
    }
}