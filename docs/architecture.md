# SWAT Architecture

This document describes how **TeamsCallingBot** hangs together at runtime. Paths below are route prefixes unless noted.

---

## Identity: Azure Bot and Entra (Azure AD)

- **Inbound Graph calling webhooks** are authenticated by validation flow in **`BotAuthenticationProvider`** (JWT / bearer checks per Communications expectations).
- **MicrosoftAppId / MicrosoftAppPassword** (Azure Bot Framework / Entra registration) configure the Calls identity consumed by **`IRequestAuthenticationProvider`**.
- **`Program.cs`** can **reuse `Graph:ClientId` → `MicrosoftAppId` and `Graph:ClientSecret` → `MicrosoftAppPassword`** when root keys are empty so REST Graph and Communications share one app registration — confirm this aligns with how your tenant registered the Bot + Graph permissions.

---

## Microsoft Graph Communications SDK

- **`CallService.Initialize()`** constructs **`CommunicationsClientBuilder`** with:
  - Application id (**`MicrosoftAppId`**)
  - **`CallbackUri`** (public HTTPS webhook for notifications)
  - **`MediaCertificateThumbprint`** + **`ServiceFqdn`** + internal/external ports for **Microsoft.Skype.Bots.Media**
- **`InitializeGraphCommunications`** gates whether the SDK starts; when `false`, **join / ProcessNotification paths are degraded** — see logs and troubleshooting.

Calls are placed via **`Client.Calls().AddAsync`** (`JoinMeetingIdMeetingInfo` or organizer URL path in **`CallService`**).

---

## Callback URI: `POST /api/calls`

**`CallsController`** (`[Route("api/calls")]`) is the HTTPS endpoint Microsoft Graph calls:

1. Reads and buffers notification body UTF-8.
2. **`ICommunicationNotificationIngest.TryIngestFromNotificationBody(body)`** parses correlation payloads (meetings, join URLs, snippets) without requiring the Communications client.
3. If **`ICallService.IsGraphClientReady`**, forwards the HTTP request through **`CommunicationsClient.ProcessNotificationAsync`** and returns the downstream status/headers.

Operational requirement: firewall + reverse proxy must preserve body and TLS termination rules suitable for webhook validation.

---

## Live audio capture

- **`CallAudioCapture`** attaches to **`ILocalAudioSocket`** PCM at **16 kHz** (recv-only, unmixed configurable at socket level).
- Writes **chunked WAV** under **`{AppContext.BaseDirectory}/captures/chunks`** (see **`AudioCaptureLayout`**).
- Each closed chunk notifies **`ILiveMeetingAudioChunkSubscriber`** via **`OnMeetingChunkWavReady`**.
- Optional **`EnableFullCallWavCapture`** merges a rolling full-call WAV in **`captures/`**.

---

## Azure Speech-to-text

- **`SpeechSettings`**: **`Provider`** = `Stub` (no cloud) vs `Azure` (SDK).
- **`AzureSpeechToTextService`** uses **`SpeechConfig.FromSubscription(key, region)`** and WAV file/stream input matching **`Microsoft.CognitiveServices.Speech`**.
- Fallback text **`(transcription unavailable)`** on failure — **presentation layer ignores** sentinel for dashboard/API aggregates (chunks not committed to rolling lists).

---

## Dashboard and live-summary pipeline

1. **`CallService`** after successful join registers **`call.Id` → dashboard meeting key** (**`ILiveCallMeetingRegistry`**) — for **`/test/join-meeting`** the key is typically the **`meetingId`** query; for **`join-url`** it defaults to **Graph call id** unless overridden elsewhere.
2. **`ILiveMeetingSummaryStore`** (`InMemoryLiveMeetingSummaryStore`) holds rolling summary stub text, transcript chunk ring, placeholder decisions/actions/risks.
3. **HTML viewer:** **`GET /swat/dashboard?meetingId=`** (**`SwatDashboardController`**).
4. **JSON viewer:** **`GET /api/swat/live-summary?meetingId=`** (**`SwatLiveSummaryController`**).

Both read the same snapshot; auto-refresh is implemented in the dashboard HTML (**meta refresh**).

---

## Transcript flow (post-meeting Graph)

Separate from live STT:

- **`EnableTranscriptRead`** + **`Graph` client credentials** wire **`GraphApplicationAccessTokenProvider`** and **`HttpClient`** to **`graph.microsoft.com`**.
- **`TranscriptGraphReader`** implements **`IPostMeetingTranscriptReader`** — uses meeting correlation (**`JoinWebUrl`** / **`onlineMeeting` id** lookups) when notifications supply enough metadata.
- If credentials disabled, **`UnavailablePostMeetingTranscriptReader`** returns structured “not configured” messaging.

Correlation path: **`CommunicationNotificationIngest`** + **`MeetingCorrelation`** store populate **`MeetingCorrelationRecord`** used by transcript Graph queries.

---

## Related files (quick map)

| Concern | Location |
|---------|----------|
| DI & binding | `Program.cs` |
| Communications join | `Services/CallService.cs` |
| Webhook ingest | `Controllers/CallsController.cs` |
| Audio + chunks | `Services/CallAudioCapture.cs`, `Services/AudioCaptureLayout.cs` |
| STT adapter | `LiveSummary/AzureSpeechToTextService.cs`, `SpeechSettings.cs` |
| Snapshot store | `LiveSummary/InMemoryLiveMeetingSummaryStore.cs` |
| Dashboard UI | `Controllers/SwatDashboardController.cs` |
