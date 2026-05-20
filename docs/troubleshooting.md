# Troubleshooting — SWAT Live Meeting Intelligence

Symptoms → checks → remediation. Applies to **`TeamsCallingBot`** Windows deployments.

---

## Wrong bot identity

**Symptoms:** `403`/`401` on webhook validation; join rejects with entitlement / unauthorized messaging; Graph logs show mismatched **`aud`** / **`appid`**.

**Checks:**

1. **`SwatCommunicationsIdentity`** startup log prints **correct app id prefix** expected by Azure Bot resource.
2. **`MicrosoftAppId`** matches Entra registration (or **`Graph:ClientId`** intentional mirror per **`Program`** binding).
3. Azure Bot Teams channel enrollment completed for **same** registration.

**Remediation:** reconcile Entra IDs; rotate secrets **`MicrosoftAppPassword` / `Graph:ClientSecret`**; ensure admin consent reapplied after permission edits.

---

## Transcript unavailable (live STT)

**Symptoms:** dashboard JSON shows no new transcript bullet lines; ops logs omit meaningful transcript prefixes; Azure portal metrics flat.

**Checks:**

1. Logs show **`Speech: Provider`** **`Azure`** and **no stub warning** (**`SwatSpeech`**).
2. **`Speech:AzureRegion`** nonempty when **`AzureKey`** set (and converse).
3. WAV chunk files emitted under **`captures/chunks/`** (**`SwatAudioCapturePaths`** confirms roots).
4. Azure Speech quotas / firewall egress from server to **`*.cognitiveservices.azure.com`** (**region-dependent** endpoints).

**Note:** sentinel **`(transcription unavailable)`** is **logged** internally but **stripped from dashboard aggregates** intentionally — distinguishes **infra failure vs demo polish**.

---

## Callback / webhook issues

**Symptoms:** Graph retries; **`POST /api/calls`** invisible in IIS logs; `502` timeouts.

**Checks:**

1. **`CallbackUri`** in appsettings identical to **incoming public URL suffix** (**`/api/calls`** casing matters by proxy rules).
2. Reverse proxy **`max body size`** sufficient (Graph notifications can exceed default NGINX **`client_max_body_size`** if mis-tuned elsewhere).
3. TLS chain valid on ingress (Graph validates certificate trust).
4. Single active instance consumes **`POST`** if sticky sessions required (**usually not**).

**Remediation:** fix DNS / cert / ARR forwarding; tail **`CallsController`** “POST /api/calls received” telemetry.

---

## Azure Speech SDK issues

**Symptoms:** `SwatSpeech` warns **region only**, **stub used**, **`Invalid subscription key`**.

**Remediation:** regenerate key; rotate **`Speech:AzureKey`**; confirm resource **region string** (**e.g.** `eastus` not display name).

---

## Chunk capture disk / WAV path issues

**Symptoms:** no **`captures`** folder; **`DirectoryNotFoundException`** in **`CallAudioCapture`** (rare permission path).

**Checks:**

1. Process identity **WRITE** ACL on **`AppContext.BaseDirectory\captures`** (**auto-created**, may fail locked-down dirs).
2. Disk free space (**chunked WAV** grows during long meetings).
3. **`SwatAssistant:EnableAudioCapture`** true and join established (**log** **`Call established; chunk capture`**).

**Remediation:** pre-create **`captures`** with permissive ACLs for service account.

---

## Graph permissions issues (REST transcript / meetings)

**Symptoms:** **`TranscriptGraphReader`** emits **credential incomplete** warnings; transcripts **404**.

**Remediation:** tenant admin consent **`OnlineMeetingTranscript`**-family permissions (**verify exact names per portal**) + **`OnlineMeetings.Read.All`** equivalents; **`Graph:TenantId`** matches meeting tenant; revisit **`JoinWebUrl` ↔ `onlineMeetingId`** resolver when notifications lack **`organizer`** — use **`Graph:DefaultOrganizerUserId`** **only where architect-approved**.

---

## Join fails when Communications initialized

Reference **`TestController`** hint string (HTTP **503**) — verify:

| Flag / value |
|----------------|
| **`InitializeGraphCommunications`** **`true`** |
| **`MicrosoftAppId`** / **`Password`** |
| **`CallbackUri`** absolute HTTPS URL |
| **`MediaCertificateThumbprint`** present + reachable cert |
| **`ServiceFqdn`** matches public ingress |

Consult **`TeamsCallingBootstrap`** critical log stack trace for **`InvalidOperationException`**.
