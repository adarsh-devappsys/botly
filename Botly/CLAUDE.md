# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Botly is a Microsoft Teams meeting bot built with ASP.NET Core (.NET 10) and the Bot Framework SDK. It joins Teams meetings via the Microsoft Graph Communications API, with the long-term goal of capturing audio, transcribing it, and generating AI-powered meeting minutes.

**Current state:** Early MVP — the bot can receive messages in Teams and join meetings when given a meeting link. Audio capture, transcription, and MoM generation are not yet implemented.

## Build & Run Commands

```bash
dotnet build              # Build the project
dotnet run                # Run locally (http://localhost:5131)
dotnet run --launch-profile https  # Run with HTTPS (https://localhost:7030)
```

No test project exists yet. No linter or formatter is configured.

## Architecture

This is a single ASP.NET Core project (not a solution with multiple projects).

### Request Flow

1. **Teams → ngrok → `BotController` (`POST /api/messages`)** — Bot Framework messages (chat). The adapter authenticates the request, then routes to `EchoBot`.
2. **Teams → ngrok → `CallsController` (`POST /api/calls`)** — Graph Communications call notifications (join/leave/status changes). Must return 200 within 3 seconds.

### Key Components

- **`Program.cs`** — DI setup. Registers Bot Framework auth, the adapter, `JoinMeetingService`, and `EchoBot`. Uses Newtonsoft.Json serialization (required by Bot Framework).
- **`EchoBot.cs`** — `ActivityHandler` subclass. Detects Teams meeting URLs in messages and delegates to `JoinMeetingService`. Handles two URL formats: full `meetup-join` links and short `/meet/` links.
- **`JoinMeetingService.cs`** — Core service. Acquires OAuth tokens via client credentials flow, resolves short meeting URLs by following redirects, parses meeting URLs to extract threadId/organizerId/tenantId, and calls `POST /v1.0/communications/calls` on the Graph API.
- **`AdapterWithErrorHandler.cs`** — `CloudAdapter` subclass with global error handling.

### Authentication Model

Single-tenant Azure AD app using client credentials (app ID + secret). The app's own tenant ID is used for all Graph API token requests regardless of the meeting's tenant. Credentials are in `appsettings.json` (MicrosoftAppId, MicrosoftAppPassword, MicrosoftAppTenantId).

### External Dependencies

- **Microsoft Graph API** — `POST /v1.0/communications/calls` to join meetings
- **ngrok** — Required for local development to expose the bot endpoints to Teams. The callback URL in `JoinMeetingService.JoinMeetingAsync` is currently hardcoded.

## Development Notes

- The ngrok callback URL in `JoinMeetingService.cs` (line ~74) must be updated when the ngrok tunnel changes.
- Meeting URL parsing handles two formats: full `meetup-join` URLs (threadId, Oid, Tid extracted from path and query `context` param) and short `/meet/` URLs (resolved via HTTP redirects first).
- The project targets `net10.0` (preview). NuGet packages: Bot Builder SDK 4.23.1, ASP.NET NewtonsoftJson 10.0.3.
