using System.Text.Json;
using Microsoft.Extensions.Logging;

namespace TeamsCallingBot.MeetingCorrelation;

/// <inheritdoc />
public sealed class CommunicationNotificationIngest : ICommunicationNotificationIngest
{
    private readonly ILogger<CommunicationNotificationIngest> _logger;
    private readonly IMeetingCorrelationStore _store;

    public CommunicationNotificationIngest(
        ILogger<CommunicationNotificationIngest> logger,
        IMeetingCorrelationStore store)
    {
        _logger = logger;
        _store = store;
    }

    /// <inheritdoc />
    public void TryIngestFromNotificationBody(string? rawBody)
    {
        try
        {
            TryIngestCore(rawBody);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "CommCorrelationIngest: unexpected failure.");
        }
    }

    private void TryIngestCore(string? rawBody)
    {
        if (string.IsNullOrWhiteSpace(rawBody))
        {
            _logger.LogInformation("CommCorrelationIngest: empty notification body; nothing parsed.");
            return;
        }

        JsonDocument doc;
        try
        {
            doc = JsonDocument.Parse(rawBody);
        }
        catch (JsonException ex)
        {
            _logger.LogWarning(ex, "CommCorrelationIngest: notification body was not valid JSON.");
            return;
        }

        using (doc)
        {
            var extracted = CommunicationCorrelationParser.Extract(doc, _logger);
            if (extracted.Count == 0)
            {
                _logger.LogInformation(
                    "CommCorrelationIngest: JSON parsed successfully but yielded zero correlated records.");

                return;
            }

            foreach (var record in extracted)
            {
                _store.Upsert(record);
            }

            LogStructuredBatchSummary(extracted);
            LogOrganizerEnrichmentDiagnostics(extracted);
        }
    }

    private void LogOrganizerEnrichmentDiagnostics(IReadOnlyList<MeetingCorrelationRecord> extracted)
    {
        if (extracted.Count == 0)
        {
            return;
        }

        var present = 0;
        var missingKeys = new List<string>(capacity: 4);

        foreach (var r in extracted)
        {
            if (!string.IsNullOrWhiteSpace(r.OrganizerUserId))
            {
                present++;
                var oid = r.OrganizerUserId!.Trim();
                _logger.LogDebug(
                    "CommCorrelationIngest OrganizerEnrichment: OrganizerUserId captured prefix={OidPrefix}… primaryKey={PrimaryKey} resourceDataSnippet={SnippetHint}",
                    oid.Length <= 8 ? oid : oid[..8] + "…",
                    r.PrimaryKey,
                    r.ResourceDataId is { Length: > 0 } ? "yes" : "no");
                continue;
            }

            missingKeys.Add(r.PrimaryKey);
            _logger.LogDebug(
                """
                CommCorrelationIngest OrganizerEnrichment: OrganizerUserId still missing after ingest (enable Debug on parser for subtree attempts).
                  primaryKey={PrimaryKey}; joinMeetingId={JoinMeetingId}; callId={CallId}; threadId={Thread}; resourceUrlPresent={HasResUrl}; resourceDataODataType={ODataHint}
                """,
                r.PrimaryKey,
                r.JoinMeetingId ?? "(none)",
                r.CallId ?? "(none)",
                r.ThreadId ?? "(none)",
                !string.IsNullOrWhiteSpace(r.ResourceUrl),
                TruncateSnippet(r.ResourceDataODataType, 120));
        }

        var missing = extracted.Count - present;
        if (missing > 0)
        {
            _logger.LogDebug(
                "CommCorrelationIngest OrganizerEnrichment batch: recordsWithOrganizerUserId={Present}; recordsMissingOrganizer={Missing}; affectedPrimaryKeys=[{Keys}]",
                present,
                missing,
                string.Join(", ", missingKeys.Select(k => TruncateSnippet(k, 60))));
        }
        else if (present > 0)
        {
            _logger.LogDebug(
                "CommCorrelationIngest OrganizerEnrichment batch: all {Count} correlated record(s) include OrganizerUserId.",
                extracted.Count);
        }
    }

    private static string? TruncateSnippet(string? s, int max) =>
        string.IsNullOrEmpty(s) ? s : (s!.Length <= max ? s : s[..max] + "…");

    private void LogStructuredBatchSummary(IReadOnlyList<MeetingCorrelationRecord> extracted)
    {
        static string JoinDistinct(IEnumerable<string?> values, int max)
        {
            var sorted = values
                .Where(v => !string.IsNullOrWhiteSpace(v))
                .Select(v => v!.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(v => v, StringComparer.OrdinalIgnoreCase);

            var s = string.Join(", ", sorted);
            return s.Length <= max ? s : s[..max] + "…";
        }

        _logger.LogInformation(
            """
            CommCorrelationIngest Stored: Records={RecordCount}
            TenantIds=[{TenantIds}]; PrimaryKeys=[{PrimaryKeys}]
            CallIds=[{CallIds}]; JoinMeetingIds=[{JoinMeetingIds}]; ThreadIds=[{ThreadIds}]; MessageIds=[{MessageIds}]
            JoinWebUrlPresent={JoinPresent}; JoinWebUrls=[{JoinWebUrls}]
            OrganizerUserIds=[{OrganizerIds}]; ChatIds=[{ChatIds}]
            ResourceUrls=[{ResourceUrls}]; ResourceDataIds=[{ResourceDataIds}]; ResourceDataTypes=[{ODataTypes}]
            MeetingInfoSnippetCaptured={MeetingCaptured}; ChatInfoSnippetCaptured={ChatCaptured}
            """,
            extracted.Count,
            JoinDistinct(extracted.Select(r => r.TenantId), 256),
            JoinDistinct(extracted.Select(r => r.PrimaryKey), 512),
            JoinDistinct(extracted.Select(r => r.CallId), 256),
            JoinDistinct(extracted.Select(r => r.JoinMeetingId), 256),
            JoinDistinct(extracted.Select(r => r.ThreadId), 256),
            JoinDistinct(extracted.Select(r => r.MessageId), 256),
            extracted.Any(r => !string.IsNullOrWhiteSpace(r.JoinWebUrl)),
            JoinDistinct(extracted.Select(r => r.JoinWebUrl), 512),
            JoinDistinct(extracted.Select(r => r.OrganizerUserId), 256),
            JoinDistinct(extracted.Select(r => r.ChatId), 256),
            JoinDistinct(extracted.Select(r => r.ResourceUrl), 768),
            JoinDistinct(extracted.Select(r => r.ResourceDataId), 512),
            JoinDistinct(extracted.Select(r => r.ResourceDataODataType), 512),
            extracted.Any(r => !string.IsNullOrWhiteSpace(r.MeetingInfoSnippet)),
            extracted.Any(r => !string.IsNullOrWhiteSpace(r.ChatInfoSnippet)));

        if (!extracted.Any(r => !string.IsNullOrWhiteSpace(r.ChatId)))
        {
            // TODO (SWAT): Most Calling notifications will not include the REST /chats/{chat-id} GUID. Next steps may require
            // joinWebUrl parsing, OnlineMeeting correlation, richer subscriptions, or delegated context.
            _logger.LogInformation(
                "CommCorrelationIngest: chatId (Graph REST chat GUID) was NOT discovered in this batch (often expected until mapping is implemented).");
        }
        else
        {
            _logger.LogInformation(
                "CommCorrelationIngest: chatId candidate(s) discovered; validate against Microsoft Graph /chats before using for chat read.");
        }
    }
}
