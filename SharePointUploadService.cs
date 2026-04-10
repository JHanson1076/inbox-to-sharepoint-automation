using System.Net.Http.Headers;

namespace Inbox2SharePoint.Services;

public class SharePointUploadService
{
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly GraphAuthService _graphAuthService;
    private readonly IConfiguration _config;
    private readonly ILogger<SharePointUploadService> _logger;

    public SharePointUploadService(
        IHttpClientFactory httpClientFactory,
        GraphAuthService graphAuthService,
        IConfiguration config,
        ILogger<SharePointUploadService> logger)
    {
        _httpClientFactory = httpClientFactory;
        _graphAuthService = graphAuthService;
        _config = config;
        _logger = logger;
    }

    public async Task UploadFileAsync(string fileName, byte[] fileBytes)
    {
        var siteId = _config["SharePoint:SiteId"]!;
        var driveId = _config["SharePoint:DriveId"]!;
        var folderPath = _config["SharePoint:FolderPath"]!;

        await UploadSmallFileAsync(siteId, driveId, folderPath, fileName,
            new MemoryStream(fileBytes));
    }

    public async Task<string> UploadSmallFileAsync(
        string siteId,
        string driveId,
        string folderPath,
        string fileName,
        Stream content)
    {
        var token = await _graphAuthService.GetAccessTokenAsync();
        var client = _httpClientFactory.CreateClient();
        client.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", token);

        // Graph Drive API — upload or overwrite a file by path
        var uploadUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}" +
                        $"/root:/{folderPath}/{fileName}:/content";

        using var streamContent = new StreamContent(content);
        streamContent.Headers.ContentType =
            new System.Net.Http.Headers.MediaTypeHeaderValue(GetMimeType(fileName));

        var response = await client.PutAsync(uploadUrl, streamContent);

        if (!response.IsSuccessStatusCode)
        {
            var error = await response.Content.ReadAsStringAsync();
            _logger.LogError("SharePoint upload failed for {FileName}: {Status} — {Error}",
                fileName, response.StatusCode, error);
            throw new InvalidOperationException(
                $"SharePoint upload failed for {fileName}: {response.StatusCode}");
        }

        _logger.LogInformation("Uploaded {FileName} to SharePoint at {FolderPath}", fileName, folderPath);
        return $"{folderPath}/{fileName}";
    }

    private static string GetMimeType(string fileName) =>
        Path.GetExtension(fileName).ToLowerInvariant() switch
        {
            ".pdf"  => "application/pdf",
            ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ".png"  => "image/png",
            ".jpg"  => "image/jpeg",
            _       => "application/octet-stream"
        };
}