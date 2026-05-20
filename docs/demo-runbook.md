# Demo Runbook — SWAT Live Meeting Intelligence

Operational steps for repeatable executive-facing demos (`TeamsCallingBot`).

---

## Before the demo

- [ ] `appsettings.json` present on host (**not committed**); matches template structure.
- [ ] **`InitializeGraphCommunications`** = **`true`**.
- [ ] **`CallbackUri`** / **`ServiceFqdn`** match public DNS + ingress.
- [ ] Valid **`MediaCertificateThumbprint`** installed on Windows host.
- [ ] **`SwatAssistant:EnableAudioCapture`** and **`EnableLiveSummary`** = **`true`** for live transcript path.
- [ ] **`Speech:Provider`** = **`Azure`** with key + region for real STT (**or Stub** only for infra-only demos).
- [ ] Teams organizer has a **scheduled Teams meeting**; obtain **Teams join meeting ID** + **passcode** (if required).

---

## Start backend

**Windows Server / IIS:** ensure site + app pool started; verify `TeamsCallingBot` process healthy.

**Command line:**

```powershell
cd C:\path\to\TeamsCallingBot
$env:ASPNETCORE_ENVIRONMENT='Production'
dotnet .\TeamsCallingBot.dll --urls "http://127.0.0.1:5088"
```

Observe startup logs (**categories** partially listed):

| Logger prefix | Meaning |
|----------------|---------|
| **`SwatAudioCapturePaths`** | Shows **`captures`** and **`chunks`** roots under **`AppContext.BaseDirectory`**. |
| **`SwatSpeech`** | Azure STT readiness vs stub. |
| **`SwatCommunicationsIdentity`** | App id prefix for Calls SDK. |
| **`TeamsCallingBootstrap`** | **Critical**: Communications init threw — joins will fail until fixed. |

---

## Join bot to meeting

### Recommended (stable **`meetingId`** ↔ dashboard URL)

Uses **join meeting ID** correlation so **`meetingId`** aligns with **`/swat/dashboard`**.

Browser or `curl`:

```text
GET https://<YOUR_HOST>/test/join-meeting?meetingId=<JOIN_MEETING_ID>&passcode=<IF_NEEDED>
```

Success response indicates joined and returns **Graph `Call Id`**.

### Alternative (`join-url`)

```text
GET https://YOUR_HOST/test/join-url?url=<URL_ENCODED_TEAMS_MEET_LINK>
```

**Note:** this path registers the live-summary session keyed by **Graph `call.Id`** unless your deployment wires a stable override — dashboard URL typically uses **`/swat/dashboard?meetingId=<CallId>`**. Prefer **`join-meeting`** for repeatable exec bookmarks.

Wait **one chunk interval** (default **60 seconds** **`LiveChunkSeconds`**, clamped server-side **15–120**) before expecting transcript momentum.

---

## Dashboard URL usage

Executive HTML (**auto-refresh ~35s**, manual **Refresh** button):

```text
https://YOUR_HOST/swat/dashboard?meetingId=<MEETING_ID_OR_KEY>
```

- After **`join-meeting`**, use the **same **`meetingId`** query parameter** passed to **`/test/join-meeting`**.

Verify JSON (**for automation / Grafana / testing**):

```text
GET https://YOUR_HOST/api/swat/live-summary?meetingId=<KEY>
```

Empty body / **404**: session not initialized — bot did not **`EnsureSession`** (join absent, live summary disabled, or mismatched **`meetingId`**).

---

## Expected logs (happy path excerpts)

Rough order only — wording may vary slightly by build:

```
POST /api/calls received (bytes=…)
Initializing Microsoft Graph Communications client…
Calls.AddAsync succeeded. Call Id: …
Live summary session registered: dashboard meetingKey prefix … call prefix …
Call established; chunk capture: captureRoot=… chunkDir=… chunk PCM bytes …
Live summary chunk processed: meetingKey prefix … chunk=…; transcript prefix …
```

Silent STT fallback (infra issue): transcripts may omit lines or placeholders not shown on dashboard (**sentinel suppressed**).

---

## Recovery / restart

| Situation | Action |
|-----------|--------|
| Stuck ingest / bad state | Restart Windows service / IIS app pool hosting **TeamsCallingBot**. |
| Media cert rotated | Deploy new thumbprint **`MediaCertificateThumbprint`**, reinstall cert, recycle app. |
| Graph webhook rejects TLS | Renew public cert chain; validate **`CallbackUri`** hits correct cluster node. |

**Clean disk (optional):** stop process; delete subdirectory **`captures/`** beneath app base (**dev only**).

**Full restart sequence:**

```powershell
Stop-Service -Name YourSwatService   # OR stop IIS site
Start-Service -Name YourSwatService
```

Re-run **`/test/join-meeting`** — **snapshots reset** (**in-memory** store **process-local** unless you refactor persistence).
