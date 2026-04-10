using Inbox2SharePoint.Data;
using Inbox2SharePoint.Services;
using Microsoft.EntityFrameworkCore;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddControllers();
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

builder.Services.AddDbContext<AppDbContext>(options =>
    options.UseSqlServer(builder.Configuration.GetConnectionString("DefaultConnection")));

builder.Services.AddHttpClient();
builder.Services.AddScoped<GraphAuthService>();
builder.Services.AddScoped<MailIngestionService>();
builder.Services.AddScoped<AttachmentService>();
builder.Services.AddScoped<SharePointUploadService>();
builder.Services.AddScoped<DedupService>();

var app = builder.Build();

app.UseSwagger();
app.UseSwaggerUI();

app.MapControllers();

app.MapGet("/health", () => Results.Ok(new { status = "ok" }));

app.MapGet("/test", () => "API is working");

app.Run();