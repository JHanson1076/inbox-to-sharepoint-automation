using System.Text.Json;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddOpenApi();

// Registering IHttpClientFactory instead of instantiating HttpClient directly
// avoids socket exhaustion under load
builder.Services.AddHttpClient();

var app = builder.Build();

if (app.Environment.IsDevelopment())
{
    app.MapOpenApi();
}

// -----------------------------------------------------------------------
// TOKEN HELPER
// Reused across all endpoints client credentials flow, no user context
// needed since this is a service to service integration
// -----------------------------------------------------------------------
async Task<string?> GetAccessToken(IConfiguration config, HttpClient client)
{
    var tokenUrl = $"https://login.microsoftonline.com/{config["AzureAd:TenantId"]}/oauth2/v2.0/token";

    var tokenContent = new FormUrlEncodedContent(new Dictionary<string, string>
    {
        { "client_id",     config["AzureAd:ClientId"]!     },
        { "client_secret", config["AzureAd:ClientSecret"]! },
        { "scope",         "https://graph.microsoft.com/.default" },
        { "grant_type",    "client_credentials" }
    });

    var response = await client.PostAsync(tokenUrl, tokenContent);

    if (!response.IsSuccessStatusCode)
        return null;

    using var json = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
    return json.RootElement.GetProperty("access_token").GetString();
}

// -----------------------------------------------------------------------
// GET /token
// Debug endpoint returns a raw token for inspection in development
// Remove or gate behind auth before any production deployment
// -----------------------------------------------------------------------
app.MapGet("/token", async (IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    var client = httpClientFactory.CreateClient();
    var token = await GetAccessToken(config, client);

    if (token == null)
        return Results.Problem("Failed to retrieve access token.");

    return Results.Json(new { access_token = token });
});

// -----------------------------------------------------------------------
// GET /mailbox
// Reads the most recent email in the configured mailbox.
// If it has attachments, downloads and saves them to disk.
// Primarily used for manual testing webhook handles the live flow.
// -----------------------------------------------------------------------
app.MapGet("/mailbox", async (IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    var client = httpClientFactory.CreateClient();
    var mailboxUserId = config["Graph:MailboxUserId"];

    var token = await GetAccessToken(config, client);
    if (token == null)
        return Results.Problem("Authentication failed.");

    client.DefaultRequestHeaders.Authorization =
        new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

    // Fetch only the fields we need keeps the payload small
    var messagesUrl =
        $"https://graph.microsoft.com/v1.0/users/{mailboxUserId}/messages" +
        "?$top=1&$orderby=receivedDateTime desc" +
        "&$select=id,subject,from,receivedDateTime,hasAttachments,bodyPreview";

    var messagesResponse = await client.GetAsync(messagesUrl);
    var messagesBody = await messagesResponse.Content.ReadAsStringAsync();

    if (!messagesResponse.IsSuccessStatusCode)
        return Results.Text(messagesBody, "application/json");

    using var messagesJson = JsonDocument.Parse(messagesBody);
    var messages = messagesJson.RootElement.GetProperty("value");

    if (messages.GetArrayLength() == 0)
        return Results.Text("No messages found.", "text/plain");

    var firstMessage = messages[0];
    var messageId = firstMessage.GetProperty("id").GetString();
    var hasAttachments = firstMessage.GetProperty("hasAttachments").GetBoolean();

    if (!hasAttachments)
        return Results.Text("Latest message has no attachments.", "text/plain");

    var attachmentsUrl =
        $"https://graph.microsoft.com/v1.0/users/{mailboxUserId}/messages/{messageId}/attachments";

    var attachmentsResponse = await client.GetAsync(attachmentsUrl);
    var attachmentsBody = await attachmentsResponse.Content.ReadAsStringAsync();

    if (!attachmentsResponse.IsSuccessStatusCode)
        return Results.Text(attachmentsBody, "application/json");

    using var attachmentsJson = JsonDocument.Parse(attachmentsBody);
    var attachments = attachmentsJson.RootElement.GetProperty("value");

    if (attachments.GetArrayLength() == 0)
        return Results.Text("No attachments found on message.", "text/plain");

    var firstAttachment = attachments[0];
    var fileName = firstAttachment.GetProperty("name").GetString();
    var contentBytes = firstAttachment.GetProperty("contentBytes").GetString();

    if (string.IsNullOrEmpty(fileName) || string.IsNullOrEmpty(contentBytes))
        return Results.Text("Attachment missing name or content.", "text/plain");

    var bytes = Convert.FromBase64String(contentBytes);
    var savePath = Path.Combine(Directory.GetCurrentDirectory(), fileName);
    await File.WriteAllBytesAsync(savePath, bytes);

    return Results.Text($"Saved file to: {savePath}");
});

// -----------------------------------------------------------------------
// POST /api/webhooks/graph
// Microsoft Graph change notification endpoint.
// Graph first sends a validation request with a validationToken query param
// Echo it back as plain text to confirm the subscription.
// After validation, Graph sends notification payloads whenever a new
// message arrives. We extract the message ID, fetch its attachments,
// and upload each file attachment directly to SharePoint.
// -----------------------------------------------------------------------
app.MapPost("/api/webhooks/graph", async (HttpRequest request, IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    // Graph subscription validation handshake
    var validationToken = request.Query["validationToken"].ToString();
    if (!string.IsNullOrEmpty(validationToken))
        return Results.Text(validationToken, "text/plain");

    using var reader = new StreamReader(request.Body);
    var body = await reader.ReadToEndAsync();

    Console.WriteLine("Webhook triggered:");
    Console.WriteLine(body);

    var json = JsonDocument.Parse(body);
    if (!json.RootElement.TryGetProperty("value", out var valueArray))
        return Results.Ok();

    var mailboxUserId = config["Graph:MailboxUserId"];

    // SharePoint destination pulled from config to keep secrets out of code
    var siteId  = config["SharePoint:SiteId"];
    var driveId = config["SharePoint:DriveId"];

    var client = httpClientFactory.CreateClient();
    var token = await GetAccessToken(config, client);

    if (token == null)
    {
        Console.WriteLine("Token error: unable to authenticate.");
        return Results.Ok();
    }

    client.DefaultRequestHeaders.Authorization =
        new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

    foreach (var item in valueArray.EnumerateArray())
    {
        if (!item.TryGetProperty("resourceData", out var resourceData) ||
            !resourceData.TryGetProperty("id", out var idProp))
            continue;

        var messageId = idProp.GetString();
        if (string.IsNullOrWhiteSpace(messageId))
            continue;

        Console.WriteLine($"Processing message ID: {messageId}");

        var attachmentsUrl =
            $"https://graph.microsoft.com/v1.0/users/{mailboxUserId}/messages/{messageId}/attachments";

        var attachmentsResponse = await client.GetAsync(attachmentsUrl);
        var attachmentsBody = await attachmentsResponse.Content.ReadAsStringAsync();

        if (!attachmentsResponse.IsSuccessStatusCode)
        {
            Console.WriteLine($"Attachment lookup failed: {attachmentsBody}");
            continue;
        }

        using var attachmentsJson = JsonDocument.Parse(attachmentsBody);
        if (!attachmentsJson.RootElement.TryGetProperty("value", out var attachmentsArray))
            continue;

        foreach (var attachment in attachmentsArray.EnumerateArray())
        {
            // Skip inline attachments (embedded images in signatures, etc.)
            if (!attachment.TryGetProperty("@odata.type", out var typeProp) ||
                typeProp.GetString() != "#microsoft.graph.fileAttachment")
                continue;

            var fileName    = attachment.GetProperty("name").GetString();
            var contentBytes = attachment.GetProperty("contentBytes").GetString();
            var contentType  = attachment.TryGetProperty("contentType", out var ctProp)
                ? ctProp.GetString()
                : "application/octet-stream";

            if (string.IsNullOrWhiteSpace(fileName) || string.IsNullOrWhiteSpace(contentBytes))
                continue;

            var bytes = Convert.FromBase64String(contentBytes);

            // PUT uploads to SharePoint creates or overwrites by filename
            var uploadUrl =
                $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/root:/{fileName}:/content";

            var fileContent = new ByteArrayContent(bytes);
            fileContent.Headers.ContentType =
                new System.Net.Http.Headers.MediaTypeHeaderValue(contentType!);

            var uploadResponse = await client.PutAsync(uploadUrl, fileContent);
            var uploadBody = await uploadResponse.Content.ReadAsStringAsync();

            Console.WriteLine($"Upload result for {fileName}: {uploadResponse.StatusCode}");
            Console.WriteLine(uploadBody);
        }
    }

    return Results.Ok();
});

// -----------------------------------------------------------------------
// GET /sharepoint-info
// Debug endpoint lists all SharePoint sites accessible to the app.
// Useful for finding siteId values during setup.
// Remove before production deployment.
// -----------------------------------------------------------------------
app.MapGet("/sharepoint-info", async (IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    var client = httpClientFactory.CreateClient();
    var token = await GetAccessToken(config, client);

    if (token == null)
        return Results.Problem("Authentication failed.");

    client.DefaultRequestHeaders.Authorization =
        new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

    var sitesResponse = await client.GetAsync("https://graph.microsoft.com/v1.0/sites?search=*");
    var sitesBody = await sitesResponse.Content.ReadAsStringAsync();

    return Results.Text(sitesBody, "application/json");
});

// -----------------------------------------------------------------------
// GET /drives
// Debug endpoint lists drives available on the configured SharePoint site.
// Useful for finding driveId values during setup.
// Remove before production deployment.
// -----------------------------------------------------------------------
app.MapGet("/drives", async (IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    var client = httpClientFactory.CreateClient();
    var siteId = config["SharePoint:SiteId"];
    var token = await GetAccessToken(config, client);

    if (token == null)
        return Results.Problem("Authentication failed.");

    client.DefaultRequestHeaders.Authorization =
        new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

    var drivesResponse = await client.GetAsync(
        $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives");
    var drivesBody = await drivesResponse.Content.ReadAsStringAsync();

    return Results.Text(drivesBody, "application/json");
});

// -----------------------------------------------------------------------
// GET /upload
// Debug endpoint uploads a hardcoded local test file to SharePoint.
// Used during development to verify upload permissions and driveId.
// Remove before production deployment.
// -----------------------------------------------------------------------
app.MapGet("/upload", async (IConfiguration config, IHttpClientFactory httpClientFactory) =>
{
    var client = httpClientFactory.CreateClient();
    var siteId  = config["SharePoint:SiteId"];
    var driveId = config["SharePoint:DriveId"];
    var filePath = config["Dev:TestFilePath"];

    if (!File.Exists(filePath))
        return Results.Text($"Test file not found: {filePath}");

    var token = await GetAccessToken(config, client);
    if (token == null)
        return Results.Problem("Authentication failed.");

    client.DefaultRequestHeaders.Authorization =
        new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

    var fileName = Path.GetFileName(filePath);
    var uploadUrl =
        $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/root:/{fileName}:/content";

    var fileBytes = await File.ReadAllBytesAsync(filePath!);
    var fileContent = new ByteArrayContent(fileBytes);
    fileContent.Headers.ContentType =
        new System.Net.Http.Headers.MediaTypeHeaderValue("text/plain");

    var uploadResponse = await client.PutAsync(uploadUrl, fileContent);
    var uploadBody = await uploadResponse.Content.ReadAsStringAsync();

    return Results.Text(uploadBody, "application/json");
});

app.Run();