# SWAT Live Meeting Intelligence

Private prototype repository: [github.com/sureskr/swat-ai-cybengg](https://github.com/sureskr/swat-ai-cybengg).

ASP.NET Core 8 (**x64**) service that joins Microsoft Teams meetings via the **Microsoft Graph Communications SDK**, receives mixed meeting audio, optionally runs **Azure Speech-to-Text**, and exposes an executive-oriented **live dashboard** and JSON API.

> **Security:** Never commit real `appsettings.json` files. Copy `appsettings.template.json` to `appsettings.json` locally (see [docs/install-guide.md](docs/install-guide.md)).

---

## Project overview

`TeamsCallingBot` is an internal prototype for **real-time meeting awareness**: join a call as a silent participant with **receive-only PCM audio**, chop audio into WAV chunks under `captures/`, transcribe chunks (stub or Azure), and accumulate a lightweight **live summary snapshot** consumed by `/swat/dashboard` and `/api/swat/live-summary`.

---

## Architecture summary

| Area | Role |
|------|------|
| **Azure Bot / Entra app** | Authenticates inbound Graph calling webhooks (`BotAuthenticationProvider`) and identifies the Calls application. |
| **Graph Communications** | Places the bot into Teams (`Calls.AddAsync`) with app-hosted media and certificate-bound edge ports. |
| **Inbound webhook** | `POST /api/calls` — correlation ingest + SDK `ProcessNotificationAsync` when Communications is initialized. |
| **Audio** | `CallAudioCapture` writes chunked WAV files; optional ML sink; STT subscriber when live summary + capture are enabled. |
| **Azure Speech** | `AzureSpeechToTextService` when `Speech:Provider` is `Azure` and key + region are set. |
| **Dashboard** | `SwatDashboardController` serves HTML at `/swat/dashboard?meetingId=…`. |

Full detail: **[docs/architecture.md](docs/architecture.md)**

---

## High-level workflow

1. **Configure** HTTPS public URL (`CallbackUri`, `ServiceFqdn`), TLS cert thumbprint for media, tenant + app IDs + secrets, and SWAT Assistant flags (`SwatAssistant` section).
2. **Start** the host (see [docs/demo-runbook.md](docs/demo-runbook.md)).
3. Graph delivers calling notifications to **`/api/calls`**.
4. **Join** via `GET /test/join-meeting?meetingId=…` or `GET /test/join-url?url=…`.
5. If audio capture + live summary are enabled, chunks are transcribed (stub/Azure) and the **dashboard meeting key** (typically `meetingId` from join-meeting path) binds to the Graph `call.Id` registry.
6. **View** transcript and stub rolling fields at **`/swat/dashboard?meetingId=<key>`**.

---

## Key capabilities

- Teams **join** (join meeting ID + optional passcode, or Teams meet URL decoding).
- **Inbound calling notifications** and optional full **Communications SDK** processing.
- **Chunked WAV capture** under `captures/` (gitignored locally).
- **Live summary store** (in-memory) — rolling text + lists + transcript chunks exposed for demos.
- **JSON API**: `GET /api/swat/live-summary?meetingId=`.
- Optional **Graph REST**: chat read and **post-meeting transcript** retrieval when credentials and permissions permit.

---

## Prerequisites

- **Windows x64** (Graph Communications Media platform expectations for this codebase).
- **.NET SDK 8** (x64), matching `TeamsCallingBot.csproj` (`Platforms`: x64).
- **Azure AD (Entra ID)** tenant with app registration(s) and Teams policies allowing the bot to join meetings.
- **Public HTTPS endpoint** terminating TLS and forwarding **`/api/calls`** (and optionally all routes) to the process.
- **TLS certificate** in the Windows certificate store (`MediaCertificateThumbprint`) matching `ServiceFqdn` for app-hosted media.
- **Azure Cognitive Services Speech** resource (subscription key + region) if using live Azure STT.

---

## Deployment overview

- Run as **Windows Server** IIS Kestrel behind reverse proxy **or** self-hosted `dotnet TeamsCallingBot.dll` bound behind TLS at the edge — the external URL must reach **`POST /api/calls`** as registered with Microsoft Graph.
- Set environment-appropriate **`appsettings.Production.json`** on the server (**not committed** — use template + secrets store or environment variables layered by your ops standard).
- Open required **TCP/UDP firewall** paths for advertised media ports (see install guide).

**Docs:** [docs/install-guide.md](docs/install-guide.md) · [docs/demo-runbook.md](docs/demo-runbook.md) · [docs/troubleshooting.md](docs/troubleshooting.md)

---

## Repository layout

```
TeamsCallingBot/
  README.md
  docs/
    architecture.md
    install-guide.md
    demo-runbook.md
    troubleshooting.md
  appsettings.template.json   ← copy to appsettings.json locally
  Controllers/, Services/, LiveSummary/, …
```

---

## Contributing / collaboration

1. Clone the private repo and copy **`appsettings.template.json` → `appsettings.json`**.
2. Fill placeholders with org-specific IDs and secrets (keep `appsettings.json` untracked).
3. Build: `dotnet build -c Release`
4. Open PRs internally; wiki pages can mirror or link into `docs/`.
