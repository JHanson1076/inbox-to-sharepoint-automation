using System.Net.Http.Headers;
using System.Text.Json;

namespace Inbox2SharePoint.Services;

public class AttachmentService
{
    private readonly HttpClient _httpClient;
    private readonly GraphAuthService _graphAuthService;
    private readonly SharePointUploadService _sharePointUploadService;
    private readonly ILogger<AttachmentService> _logger;

    private static readonly HashSet<string> AllowedExtensions =
        new(StringComparer.OrdinalIgnoreCase) { ".pdf", ".docx", ".xlsx", ".png", ".jpg" };

    private const long MaxFileSizeBytes = 25 * 1024 * 1024; // 25 MB

    public AttachmentService(
        IHttpClientFactory httpClientFactory,
        GraphAuthService graphAuthService,
        SharePointUploadService sharePointUploadService,
        ILogger<AttachmentService> logger)
    {
        _httpClient = httpClientFactory.CreateClient();
        _graphAuthService = graphAuthService;
        _sharePointUploadService = sharePointUploadService;
        _logger = logger;
    }

    public async Task ProcessMessageAttachmentsAsync(string userId, string messageId)
    {
        var token = await _graphAuthService.GetAccessTokenAsync();
        _httpClient.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", token);

        var url = $"https://graph.microsoft.com/v1.0/users/{userId}/messages/{messageId}/attachments";
        var response = await _httpClient.GetAsync(url);

        if (!response.IsSuccessStatusCode)
        {
            _logger.LogError("Failed to fetch attachments for message {MessageId}: {Status}",
                messageId, response.StatusCode);
            return;
        }

        var json = await response.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);

        foreach (var attachment in doc.RootElement.GetProperty("value").EnumerateArray())
        {
            // Graph returns both file and item attachments — only handle file attachments
            var odataType = attachment.GetProperty("@odata.type").GetString();
            if (odataType != "#microsoft.graph.fileAttachment")
                continue;

            var fileName = attachment.GetProperty("name").GetString() ?? "unknown";
            var extension = Path.GetExtension(fileName);
            var sizeBytes = attachment.GetProperty("size").GetInt64();

            if (!AllowedExtensions.Contains(extension))
            {
                _logger.LogWarning("Skipping attachment {FileName} — extension not allowed", fileName);
                continue;
            }

            if (sizeBytes > MaxFileSizeBytes)
            {
                _logger.LogWarning("Skipping attachment {FileName} — exceeds size limit ({Size} bytes)",
                    fileName, sizeBytes);
                continue;
            }

            // Graph returns file content as base64-encoded contentBytes
            var contentBase64 = attachment.GetProperty("contentBytes").GetString()!;
            var fileBytes = Convert.FromBase64String(contentBase64);

            await _sharePointUploadService.UploadFileAsync(fileName, fileBytes);
            _logger.LogInformation("Uploaded attachment {FileName} from message {MessageId}", fileName, messageId);
        }
    }
}