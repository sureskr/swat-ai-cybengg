# Install Guide — SWAT Teams Calling Bot

This guide covers provisioning Azure resources, configuring the host, and running **TeamsCallingBot** on Windows for internal pilots.

---

## 1. Local configuration bootstrap

```powershell
cd TeamsCallingBot
Copy-Item appsettings.template.json appsettings.json -Force
# Edit appsettings.json — NEVER commit secrets
```

All placeholders in **`appsettings.template.json`** (`<REPLACE_WITH_…>`) must be substituted with organizational values appropriate to your environment.

---

## 2. Azure Bot Framework / Entra app registration

1. In **[Microsoft Azure Portal](https://portal.azure.com/)** → Microsoft Entra ID → **App registrations** → register an application (**single-tenant** unless you have multi-tenant requirements).
2. Create a **client secret** (or approved secret pattern your org mandates). Record:
   - **Application (client) ID**
   - **Directory (tenant) ID**
   - **Client secret value**
3. Link or create matching **Azure Bot** resource **or** reuse the same registration as permitted by Teams policy documentation for **Calling bots**. Verify **Messaging endpoint is not conflicting** — Graph Communications bots use webhook URLs distinct from Bot Framework ABS message endpoints depending on topology; align with tenant guidance.
4. Map credentials into **`appsettings.json`** under **`MicrosoftAppId` / `MicrosoftAppPassword`** or rely on **`Graph:ClientId` / `Graph:ClientSecret`** copy-up behavior (see **`Program.PostConfigure`**).

---

## 3. Microsoft Graph API permissions (application vs delegated)

Consult current Microsoft Docs for Teams calling bots; typical **application permissions** researched during internal pilots include (names change — verify portal):

| Permission | Typical use |
|------------|--------------|
| `Calls.JoinGroupCall.All` **or** `Calls.AccessMedia.All` (as required by platform) | Join meetings / media |
| `OnlineMeetings.Read.All` | Discover online meetings via Graph |
| Online meeting transcript permissions (e.g. `OnlineMeetingTranscript.Read.All` as GA permits) | Post-meeting VTT ingestion |

Grant **tenant admin consent** for application permissions used in production demos.

Configure flags:

- **`Graph:EnableTranscriptRead`** — post-meeting transcripts.
- **`Graph:EnableChatRead`** — meeting chat REST read (**optional**, requires Chat.* permissions matched to product).

Populate **`Graph:DefaultOrganizerUserId`** (Azure AD user object ID) **only when** troubleshooting organizer-scoped lookups in dev.

---

## 4. Teams application access policy / resource accounts

Administrators must permit the Azure Bot identity to participate in Teams meetings assigned to organizational policies (**application access policies**, **calling policy**, assigned phone system / Meetings policies as applicable).

Internal checklist:

- Teams admin center policies allow **third-party or custom bots** joining meetings consistent with Teams architecture for **application-hosted media** bots.
- If using **Teams resource account** workflows, associate the bot correctly per Teams voice / meetings documentation.

Exact menu locations change in Microsoft Admin centers — cite your tenant’s CAB-approved runbook URLs in your wiki appendix.

---

## 5. Azure Speech setup (live transcription)

1. Create **Speech** resource in Azure (speech-to-text cognitive service).
2. Copy **subscription key** and **region** (e.g. `eastus`).
3. **`appsettings.json`**:

```json
"Speech": {
  "Provider": "Azure",
  "AzureKey": "<REPLACE_WITH_AZURE_SPEECH_RESOURCE_KEY>",
  "AzureRegion": "<REPLACE_WITH_AZURE_SPEECH_REGION>",
  "Language": "en-US"
}
```

4. Restart service. Logs under category **`SwatSpeech`** indicate whether Azure SDK path is chosen vs stub (**`Speech:Provider`** incomplete → stub).

See [troubleshooting.md](troubleshooting.md) when STT silently falls back.

---

## 6. Windows Server deployment prerequisites

### Certificate

- Provision TLS certificate for **`ServiceFqdn`** (public hostname).
- Install in **Local Machine** store; copy **thumbprint** (no spaces, hex) → **`MediaCertificateThumbprint`**.
- Internal + external **`MediaInternalPort`** / **`MediaInstanceExternalPort`** must match ingress **UDP/TCP mapping** advertised to Microsoft Teams media edge expectations (follow Communications SDK sizing guidance).

### Ports & networking

- **HTTPS** terminates at reverse proxy forwarding to ASP.NET (**Kestrel** host port configurable by deployment manifest).
- **Media platform** ports reachable from Teams cloud for your edge IP / FQDN.

### Hosting options

**A. Self-contained Kestrel (common for pilots)**

```powershell
dotnet publish -c Release -r win-x64 --self-contained false
# Deploy publish output folder to `C:\apps\TeamsCallingBot\` (example)
dotnet TeamsCallingBot.dll --urls https://+:443
```

Prefer binding via **certificate configuration** aligned with IIS or reverse proxy offload — simplest pilot: IIS **ASP.NET Core Module** forwarding to **`http://localhost:5xxx`**.

**B. IIS + reverse proxy**

- Install ASP.NET Core Hosting Bundle (**8.x** matching target framework).
- App pool **64-bit**.
- **`web.config`** from `dotnet publish` output.

Reverse proxy (**Windows Application Request Routing**, **nginx**, **HAProxy**) must:

1. Preserve **`POST /api/calls`** body size (**≥** Graph max notification payload).
2. Forward **HTTPS** public chain trusted by Graph.

---

## 7. Startup commands (examples)

Development:

```powershell
cd TeamsCallingBot
dotnet run -c Release
```

Production-ish (listening URL example only — adjust bindings):

```powershell
$env:ASPNETCORE_ENVIRONMENT = 'Production'
dotnet .\TeamsCallingBot.dll --urls "http://127.0.0.1:5088"
```

IIS terminates TLS and proxies to **`http://127.0.0.1:5088`**.

---

## 8. Configuration keys checklist

| Setting | Meaning |
|---------|---------|
| **`CallbackUri`** | Public `https://.../api/calls` reaching this service |
| **`ServiceFqdn`** | Hostname Clients use for media (often same as ingress FQDN) |
| **`InitializeGraphCommunications`** | `true` to enable Calls SDK + joins |
| **`SwatAssistant:EnableAudioCapture`** | WAV chunk capture |
| **`SwatAssistant:EnableLiveSummary`** | Populate live summary snapshot + subscribe STT |
| **`Speech:Provider`** | `Azure` vs `Stub` |

---

## 9. Firewall & reverse-proxy requirements (summary)

- **TCP 443** from internet → reverse proxy (**Graph calling webhooks**).
- Application-controlled **media UDP/TCP** ports per SKU / deployment profile.
- Optionally restrict admin paths via internal-only networking for **`/test/*`** endpoints in production (**do not expose join helpers to anonymous internet without auth hardening** — treat as administrator-only or remove routes for locked-down builds).
