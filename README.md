# Inbox to SharePoint Automation

An event driven ASP.NET Core application that automatically processes incoming emails and uploads attachments to SharePoint using Microsoft Graph API.

# Overview

This application listens for new email events via Microsoft Graph webhooks, retrieves message attachments, and uploads them directly to a SharePoint document library.
It eliminates manual email processing by creating a fully automated pipeline between Outlook and SharePoint.

# Architecture

- Microsoft Graph Webhooks → Detect new emails
- ASP.NET Core API → Receives webhook notifications
- Graph API → Fetches email and attachments
- SharePoint API → Uploads files to document library

# Features

- OAuth2 Client Credentials authentication with Azure AD
- Real time email monitoring via Graph subscriptions
- Automatic attachment extraction and processing
- Uploads files to SharePoint document libraries
- Handles webhook validation and event parsing

# Tech Stack

- C# / ASP.NET Core
- Microsoft Graph API
- Azure AD App Registration
- SharePoint Online
- Ngrok (for webhook tunneling)

# Setup

1. Register an Azure AD application
2. Add Microsoft Graph permissions:
   - Mail.Read
   - Files.ReadWrite.All
   - Sites.Read.All
3. Configure `appsettings.json` using `appsettings.example.json`
4. Run the application:
   ```bash
   dotnet run
