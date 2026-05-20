using Microsoft.Extensions.Options;
using TeamsCallingBot.Models;

namespace TeamsCallingBot.Transcripts;

/// <summary>
/// Returned when Graph credentials are absent — mirrors <see cref="TranscriptGraphReader"/> early failures without requiring MSAL registration.
/// </summary>
public sealed class UnavailablePostMeetingTranscriptReader : IPostMeetingTranscriptReader
{
    private readonly ILogger<UnavailablePostMeetingTranscriptReader> _logger;
    private readonly GraphSettings _graph;

    public UnavailablePostMeetingTranscriptReader(
        ILogger<UnavailablePostMeetingTranscriptReader> logger,
        IOptions<GraphSettings> graphOptions)
    {
        _logger = logger;
        _graph = graphOptions.Value;
    }

    /// <inheritdoc />
    public Task<MeetingTranscriptQueryResult> GetByJoinMeetingIdAsync(
        string joinMeetingId,
        CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(joinMeetingId))
        {
            return Task.FromResult(MeetingTranscriptQueryResult.Fail(
                "MISSING_MEETING_ID",
                "Provide meetingId query parameter (Teams joinMeetingId).",
                TranscriptGraphReader.PermissionDocumentationHints));
        }

        if (!_graph.EnableTranscriptRead)
        {
            _logger.LogInformation(
                "Transcript Graph retrieval skipped: Graph:EnableTranscriptRead is false (post-meeting transcript API disabled in configuration).");

            return Task.FromResult(MeetingTranscriptQueryResult.Fail(
                "TRANSCRIPT_READ_DISABLED",
                "Graph transcript retrieval is disabled. Set Graph:EnableTranscriptRead to true with TenantId, ClientId, and ClientSecret, then add the required transcript permissions.",
                TranscriptGraphReader.PermissionDocumentationHints));
        }

        _logger.LogWarning(
            "Transcript Graph retrieval unavailable: Graph:TenantId, Graph:ClientId, or Graph:ClientSecret is missing; cannot acquire an application token.");

        return Task.FromResult(MeetingTranscriptQueryResult.Fail(
            "MISSING_GRAPH_CREDENTIALS",
            "Configure Graph:TenantId, Graph:ClientId, and Graph:ClientSecret for Microsoft Graph application access.",
            TranscriptGraphReader.PermissionDocumentationHints));
    }
}
