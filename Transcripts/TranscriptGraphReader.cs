using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Net.Mime;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Options;
using TeamsCallingBot.MeetingCorrelation;
using TeamsCallingBot.Models;
using TeamsCallingBot.Services;

namespace TeamsCallingBot.Transcripts;

/// <summary>
/// Post-meeting Teams transcripts via Graph (<c>/users/{{organizer}}/onlineMeetings/.../transcripts</c>).
/// Does not subscribe to live transcription or streaming callbacks.
/// </summary>
/// <remarks>
/// Required Graph application permissions typically include <c>OnlineMeetingTranscript.Read.All</c> or meeting-scoped <c>OnlineMeetingTranscript.Read.Chat</c>.
/// Tenant admins may need an application access policy authorizing this application for the organizer user id used in REST paths —
/// see Microsoft Learn <see href="https://learn.microsoft.com/en-us/graph/cloud-communication-online-meeting-application-access-policy">application access policy</see>.
/// </remarks>
public sealed class TranscriptGraphReader : IPostMeetingTranscriptReader
{
    internal static readonly string[] PermissionDocumentationHints =
    [
        "Microsoft Graph application permission OnlineMeetingTranscript.Read.All (organization-wide transcripts) or OnlineMeetingTranscript.Read.Chat (private scheduled meetings / resource-specific consent per Microsoft docs).",
        "Application access policies may be required so the app can access online meetings on behalf of the organizer user id in the REST URL — see cloud-communication-online-meeting-application-access-policy.",
        "Post-meeting transcripts are created after Teams finishes processing; none may exist until some time after the meeting ends (live captions/streaming are out of scope for this reader)."
    ];

    private readonly ILogger<TranscriptGraphReader> _logger;
    private readonly GraphSettings _graph;
    private readonly GraphApplicationAccessTokenProvider _tokenProvider;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly IMeetingCorrelationStore _correlationStore;

    public TranscriptGraphReader(
        ILogger<TranscriptGraphReader> logger,
        IOptions<GraphSettings> graphOptions,
        GraphApplicationAccessTokenProvider tokenProvider,
        IHttpClientFactory httpClientFactory,
        IMeetingCorrelationStore correlationStore)
    {
        _logger = logger;
        _graph = graphOptions.Value;
        _tokenProvider = tokenProvider;
        _httpClientFactory = httpClientFactory;
        _correlationStore = correlationStore;
    }

    /// <inheritdoc />
    public async Task<MeetingTranscriptQueryResult> GetByJoinMeetingIdAsync(
        string joinMeetingId,
        CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(joinMeetingId))
        {
            return MeetingTranscriptQueryResult.Fail(
                "MISSING_MEETING_ID",
                "Provide meetingId query parameter (Teams joinMeetingId).",
                PermissionDocumentationHints);
        }

        if (!_graph.EnableTranscriptRead)
        {
            _logger.LogInformation(
                "Transcript Graph retrieval skipped: Graph:EnableTranscriptRead is false (post-meeting transcript API disabled in configuration).");

            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_READ_DISABLED",
                "Graph transcript retrieval is disabled. Set Graph:EnableTranscriptRead to true with TenantId, ClientId, and ClientSecret, then add the required transcript permissions.",
                PermissionDocumentationHints);
        }

        if (!_graph.HasClientCredentials)
        {
            _logger.LogWarning(
                "Transcript Graph retrieval skipped: Graph tenant/client credentials are incomplete (TenantId, ClientId, ClientSecret required).");

            return MeetingTranscriptQueryResult.Fail(
                "MISSING_GRAPH_CREDENTIALS",
                "Configure Graph:TenantId, Graph:ClientId, and Graph:ClientSecret for application access to Microsoft Graph.",
                PermissionDocumentationHints);
        }

        HttpClient http;
        try
        {
            http = _httpClientFactory.CreateClient(GraphHttpClientDefaults.TeamsGraphRest);
        }
        catch (InvalidOperationException ex)
        {
            _logger.LogWarning(
                ex,
                "Named Graph HttpClient '{Name}' is not registered. Enable Graph:EnableChatRead or Graph:EnableTranscriptRead with valid credentials so the client is configured at startup.",
                GraphHttpClientDefaults.TeamsGraphRest);

            return MeetingTranscriptQueryResult.Fail(
                "GRAPH_HTTP_NOT_CONFIGURED",
                "Microsoft Graph REST HttpClient is not registered. Ensure at least one of Graph:EnableChatRead or Graph:EnableTranscriptRead is true with complete credentials, then restart.",
                PermissionDocumentationHints);
        }

        var record = _correlationStore.TryGetLatestByJoinMeetingId(joinMeetingId.Trim());
        if (record is null)
        {
            _logger.LogWarning(
                "Transcript lookup: no correlation record for joinMeetingId (normalized match). Ensure /api/calls notifications populated in-memory correlation for this meeting.");

            return MeetingTranscriptQueryResult.Fail(
                "CORRELATION_NOT_FOUND",
                "No in-process correlation row matches this joinMeetingId. Join a meeting or ingest calling notifications so JoinMeetingId and organizerUserId are captured before requesting a transcript.",
                PermissionDocumentationHints);
        }

        if (!TryResolveOrganizerObjectId(record, out var organizerId))
        {
            _logger.LogWarning(
                "Transcript lookup: correlation record is missing a valid organizer user ObjectId (Azure AD GUID). Graph application transcript paths require /users/{{organizerId}}/onlineMeetings/...");

            return MeetingTranscriptQueryResult.Fail(
                "CORRELATION_MISSING_ORGANIZER",
                "Correlation does not include organizerUserId as a GUID. Post-meeting transcript REST calls need the meeting organizer's user id in the URL; improve /api/calls parsing or correlation to capture organizer identity, or set Graph:DefaultOrganizerUserId for controlled testing.",
                PermissionDocumentationHints);
        }

        string token;
        try
        {
            token = await _tokenProvider.AcquireAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph token acquisition failed; cannot read transcripts.");

            return MeetingTranscriptQueryResult.Fail(
                "GRAPH_TOKEN_FAILED",
                $"Could not acquire Microsoft Graph application token: {ex.Message}",
                PermissionDocumentationHints);
        }

        var joinKey = record.JoinMeetingId?.Trim() ?? joinMeetingId.Trim();
        var forbiddenResolve = false;

        string? onlineMeetingId = null;

        foreach (var candidate in DistinctJoinKeyVariants(joinKey))
        {
            var joinFilter = BuildJoinMeetingIdODataFilter(candidate);
            var (id, outcome) = await QueryOnlineMeetingIdByFilterAsync(
                    http,
                    token,
                    organizerId,
                    joinFilter,
                    cancellationToken)
                .ConfigureAwait(false);

            if (outcome == GraphQueryOutcome.Forbidden)
            {
                forbiddenResolve = true;
            }

            if (!string.IsNullOrEmpty(id))
            {
                onlineMeetingId = id;
                break;
            }
        }

        if (onlineMeetingId is null && !string.IsNullOrWhiteSpace(record.JoinWebUrl))
        {
            var webFilter = BuildJoinWebUrlODataFilter(record.JoinWebUrl.Trim());
            var (id, outcome) = await QueryOnlineMeetingIdByFilterAsync(
                    http,
                    token,
                    organizerId,
                    webFilter,
                    cancellationToken)
                .ConfigureAwait(false);

            if (outcome == GraphQueryOutcome.Forbidden)
            {
                forbiddenResolve = true;
            }

            onlineMeetingId = id;
        }

        if (forbiddenResolve && string.IsNullOrEmpty(onlineMeetingId))
        {
            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_PERMISSION_DENIED",
                "Microsoft Graph returned HTTP 403 while resolving or reading meeting transcripts. Grant OnlineMeetingTranscript.Read.All or OnlineMeetingTranscript.Read.Chat (and meeting list permissions as required), confirm admin consent, and verify application access policies for online meetings on behalf of the organizer user.",
                PermissionDocumentationHints);
        }

        if (string.IsNullOrEmpty(onlineMeetingId))
        {
            return MeetingTranscriptQueryResult.Fail(
                "ONLINE_MEETING_NOT_RESOLVED",
                "Graph did not return an onlineMeeting id for this joinMeetingId and organizer. The meeting may have expired, IDs may differ from the calendar-backed online meeting Graph expects, or listing may be blocked by policy.",
                PermissionDocumentationHints);
        }

        var (transcriptId, transcriptForbidden) = await TryGetLatestTranscriptIdAsync(http, token, organizerId, onlineMeetingId, cancellationToken)
            .ConfigureAwait(false);

        if (transcriptForbidden)
        {
            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_PERMISSION_DENIED",
                "Microsoft Graph returned HTTP 403 when listing transcripts. Grant OnlineMeetingTranscript.Read.All or OnlineMeetingTranscript.Read.Chat (admin consent) and configure application access policies if your tenant requires them for app-only transcript access.",
                PermissionDocumentationHints);
        }

        if (string.IsNullOrEmpty(transcriptId))
        {
            _logger.LogInformation(
                "Transcript list empty for organizer prefix {OrganizerPrefix}… onlineMeeting id prefix {OmPrefix}… (post-meeting artifact may not exist yet).",
                Trunc(organizerId, 8),
                Trunc(onlineMeetingId, 12));

            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_NOT_AVAILABLE",
                "No transcript metadata was returned for this online meeting. Wait until Teams finishes generating the post-meeting transcript, verify transcription was enabled for the meeting, and confirm application permissions/policies.",
                PermissionDocumentationHints);
        }

        var vtt = await TryDownloadTranscriptVttAsync(http, token, organizerId, onlineMeetingId, transcriptId, cancellationToken)
            .ConfigureAwait(false);

        if (vtt == "__forbidden__")
        {
            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_PERMISSION_DENIED",
                "Microsoft Graph returned HTTP 403 when downloading transcript content. Grant OnlineMeetingTranscript.Read.All or OnlineMeetingTranscript.Read.Chat and verify application access policies for the organizer user.",
                PermissionDocumentationHints);
        }

        if (vtt is null)
        {
            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_CONTENT_UNAVAILABLE",
                "Transcript metadata existed but transcript content could not be downloaded (HTTP error or unexpected response).",
                PermissionDocumentationHints);
        }

        try
        {
            var segments = WebVttCueParser.Parse(vtt);

            _logger.LogInformation(
                "Transcript content parsed: cues={CueCount} (organizer prefix {OrganizerPrefix}…).",
                segments.Count,
                Trunc(organizerId, 8));

            return MeetingTranscriptQueryResult.Success(segments);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Transcript VTT parsing failed.");

            return MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_PARSE_FAILED",
                "Downloaded transcript body could not be parsed as WEBVTT.",
                PermissionDocumentationHints);
        }
    }

    private bool TryResolveOrganizerObjectId(MeetingCorrelationRecord record, out string organizerId)
    {
        organizerId = string.Empty;

        if (!string.IsNullOrWhiteSpace(record.OrganizerUserId))
        {
            var trimmed = record.OrganizerUserId.Trim();
            if (Guid.TryParse(trimmed, out _))
            {
                organizerId = trimmed;

                return true;
            }
        }

        if (!string.IsNullOrWhiteSpace(_graph.DefaultOrganizerUserId))
        {
            var fallback = _graph.DefaultOrganizerUserId.Trim();
            if (Guid.TryParse(fallback, out _))
            {
                _logger.LogWarning(
                    "OrganizerUserId missing from correlation; using Graph:DefaultOrganizerUserId fallback for Phase 3B testing.");

                organizerId = fallback;

                return true;
            }
        }

        return false;
    }

    private enum GraphQueryOutcome
    {
        Found,
        NotFound,
        Forbidden,
        Failed,
    }

    private static IEnumerable<string> DistinctJoinKeyVariants(string joinMeetingId)
    {
        var trimmed = joinMeetingId.Trim();
        yield return trimmed;

        var collapsed = Regex.Replace(trimmed, @"\s+", "", RegexOptions.CultureInvariant);
        if (!string.Equals(collapsed, trimmed, StringComparison.Ordinal))
        {
            yield return collapsed;
        }
    }

    private static string BuildJoinMeetingIdODataFilter(string joinMeetingIdCandidate) =>
        $"joinMeetingIdSettings/joinMeetingId eq '{OdataStringLiteral(joinMeetingIdCandidate)}'";

    private static string BuildJoinWebUrlODataFilter(string joinWebUrl) =>
        $"joinWebUrl eq '{OdataStringLiteral(joinWebUrl)}'";

    private async Task<(string? id, GraphQueryOutcome outcome)> QueryOnlineMeetingIdByFilterAsync(
        HttpClient http,
        string token,
        string organizerUserId,
        string filterExpression,
        CancellationToken cancellationToken)
    {
        var orgSeg = Uri.EscapeDataString(organizerUserId.Trim());
        var filterSeg = Uri.EscapeDataString(filterExpression);
        var relativeUri = $"users/{orgSeg}/onlineMeetings?$filter={filterSeg}";

        _logger.LogDebug(
            "Graph onlineMeetings GET final relative URI (v1.0 base): {RequestUri}",
            relativeUri);

        _logger.LogDebug(
            "Graph onlineMeetings OData $filter decoded: {DecodedFilter}",
            Truncate(filterExpression, 512));

        using var req = new HttpRequestMessage(HttpMethod.Get, relativeUri);

        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue(MediaTypeNames.Application.Json));
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        HttpResponseMessage resp;
        try
        {
            resp = await http.SendAsync(req, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph onlineMeetings filter request failed.");

            return (null, GraphQueryOutcome.Failed);
        }

        var body = resp.Content is null ? string.Empty : await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);

        if (resp.StatusCode == HttpStatusCode.Forbidden)
        {
            LogPermissionDenied(
                $"GET users/{{id}}/onlineMeetings?$filter=… HTTP {(int)resp.StatusCode}",
                body);

            return (null, GraphQueryOutcome.Forbidden);
        }

        if (!resp.IsSuccessStatusCode)
        {
            _logger.LogWarning(
                "Graph onlineMeetings list failed: status={Status} body={Body}",
                (int)resp.StatusCode,
                Truncate(body, 1800));

            return (null, GraphQueryOutcome.Failed);
        }

        try
        {
            using var doc = JsonDocument.Parse(body);

            if (!doc.RootElement.TryGetProperty("value", out var arr) || arr.ValueKind != JsonValueKind.Array || arr.GetArrayLength() == 0)
            {
                return (null, GraphQueryOutcome.NotFound);
            }

            foreach (var el in arr.EnumerateArray())
            {
                var id = TryGetString(el, "id");

                if (!string.IsNullOrWhiteSpace(id))
                {
                    return (id.Trim(), GraphQueryOutcome.Found);
                }
            }
        }
        catch (JsonException ex)
        {
            _logger.LogWarning(ex, "Graph onlineMeetings JSON parse failed.");

            return (null, GraphQueryOutcome.Failed);
        }

        return (null, GraphQueryOutcome.NotFound);
    }

    private async Task<(string? transcriptId, bool forbidden)> TryGetLatestTranscriptIdAsync(
        HttpClient http,
        string token,
        string organizerUserId,
        string onlineMeetingId,
        CancellationToken cancellationToken)
    {
        var orgSeg = Uri.EscapeDataString(organizerUserId.Trim());
        var omSeg = Uri.EscapeDataString(onlineMeetingId.Trim());

        using var req = new HttpRequestMessage(
            HttpMethod.Get,
            $"users/{orgSeg}/onlineMeetings/{omSeg}/transcripts");

        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue(MediaTypeNames.Application.Json));
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        HttpResponseMessage resp;
        try
        {
            resp = await http.SendAsync(req, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph transcripts list HTTP request failed.");

            return (null, false);
        }

        var body = resp.Content is null ? string.Empty : await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);

        if (resp.StatusCode == HttpStatusCode.Forbidden)
        {
            LogPermissionDenied(
                $"GET users/{{id}}/onlineMeetings/{{id}}/transcripts HTTP {(int)resp.StatusCode}",
                body);

            return (null, true);
        }

        if (!resp.IsSuccessStatusCode)
        {
            _logger.LogWarning(
                "Graph transcripts list failed: status={Status} body={Body}",
                (int)resp.StatusCode,
                Truncate(body, 1800));

            return (null, false);
        }

        try
        {
            using var doc = JsonDocument.Parse(body);

            if (!doc.RootElement.TryGetProperty("value", out var arr) || arr.ValueKind != JsonValueKind.Array)
            {
                return (null, false);
            }

            string? bestId = null;
            DateTimeOffset bestTs = DateTimeOffset.MinValue;

            foreach (var el in arr.EnumerateArray())
            {
                var tid = TryGetString(el, "id");

                if (string.IsNullOrWhiteSpace(tid))
                {
                    continue;
                }

                DateTimeOffset ts = DateTimeOffset.MinValue;

                if (el.TryGetProperty("createdDateTime", out var cdt)
                    && cdt.ValueKind == JsonValueKind.String
                    && DateTimeOffset.TryParse(cdt.GetString(), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal,
                        out var parsed))
                {
                    ts = parsed.ToUniversalTime();
                }

                if (bestId is null || ts >= bestTs)
                {
                    bestTs = ts;
                    bestId = tid.Trim();
                }
            }

            return (bestId, false);
        }
        catch (JsonException ex)
        {
            _logger.LogWarning(ex, "Graph transcripts JSON parse failed.");

            return (null, false);
        }
    }

    private async Task<string?> TryDownloadTranscriptVttAsync(
        HttpClient http,
        string token,
        string organizerUserId,
        string onlineMeetingId,
        string transcriptId,
        CancellationToken cancellationToken)
    {
        var orgSeg = Uri.EscapeDataString(organizerUserId.Trim());
        var omSeg = Uri.EscapeDataString(onlineMeetingId.Trim());
        var trSeg = Uri.EscapeDataString(transcriptId.Trim());

        using var req = new HttpRequestMessage(
            HttpMethod.Get,
            $"users/{orgSeg}/onlineMeetings/{omSeg}/transcripts/{trSeg}/content?$format=text%2Fvtt");

        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("text/vtt"));
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue(MediaTypeNames.Text.Plain));
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        HttpResponseMessage resp;
        try
        {
            resp = await http.SendAsync(req, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph transcript content HTTP request failed.");

            return null;
        }

        var body = resp.Content is null ? string.Empty : await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);

        if (resp.StatusCode == HttpStatusCode.Forbidden)
        {
            LogPermissionDenied(
                $"GET …/transcripts/{{id}}/content HTTP {(int)resp.StatusCode}",
                body);

            return "__forbidden__";
        }

        if (!resp.IsSuccessStatusCode)
        {
            _logger.LogWarning(
                "Graph transcript content failed: status={Status} body={Body}",
                (int)resp.StatusCode,
                Truncate(body, 1800));

            return null;
        }

        return body.Length > 0 ? body : null;
    }

    private void LogPermissionDenied(string operationLabel, string body)
    {
        _logger.LogWarning(
            "Graph transcript permission/policy denial on {Operation}. Ensure admin-consented application permissions OnlineMeetingTranscript.Read.All or OnlineMeetingTranscript.Read.Chat and, where required, application access policies for online meetings on behalf of the organizer user. Response snippet: {Snippet}",
            operationLabel,
            Truncate(body, 1500));

        _logger.LogWarning(
            "If consent looks correct but calls still fail with HTTP 403, verify tenant application access policies for Cloud Communication APIs (online meetings / transcripts) allow this application for the organizer mailbox/user.");
    }

    private static string OdataStringLiteral(string value) => value.Replace("'", "''", StringComparison.Ordinal);

    private static string? TryGetString(JsonElement el, string name) =>
        el.TryGetProperty(name, out var p) && p.ValueKind == JsonValueKind.String ? p.GetString() : null;

    private static string Truncate(string s, int max) =>
        s.Length <= max ? s : s[..max] + "…";

    private static string Trunc(string s, int len) =>
        s.Length <= len ? s : s[..len] + "…";
}
