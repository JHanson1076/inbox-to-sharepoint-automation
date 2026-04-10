using Inbox2SharePoint.Models;
using Inbox2SharePoint.Services;
using Microsoft.AspNetCore.Mvc;

namespace Inbox2SharePoint.Controllers;

[ApiController]
[Route("api/webhooks/graph")]
public class GraphWebhookController : ControllerBase
{
    private readonly MailIngestionService _mailIngestionService;
    private readonly ILogger<GraphWebhookController> _logger;

    public GraphWebhookController(
        MailIngestionService mailIngestionService,
        ILogger<GraphWebhookController> logger)
    {
        _mailIngestionService = mailIngestionService;
        _logger = logger;
    }

    [HttpPost]
    public async Task<IActionResult> ReceiveNotifications(
        [FromQuery(Name = "validationToken")] string? validationToken,
        [FromBody] GraphNotificationEnvelope? payload)
    {
        // Graph validation handshake
        if (!string.IsNullOrWhiteSpace(validationToken))
        {
            return Content(validationToken, "text/plain");
        }

        if (payload?.Value == null || payload.Value.Count == 0)
        {
            return Ok();
        }

        foreach (var notification in payload.Value)
        {
            try
            {
                await _mailIngestionService.ProcessNotificationAsync(notification);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed processing notification for resource {Resource}", notification.Resource);
            }
        }

        return Ok();
    }
}