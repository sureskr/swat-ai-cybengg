namespace TeamsCallingBot.Transcripts;

/// <summary>Outcome of a post-meeting transcript lookup (Graph REST); does not assume live streaming.</summary>
public sealed record MeetingTranscriptQueryResult(
    IReadOnlyList<TranscriptSegment> Segments,
    string? ErrorCode,
    string? Message,
    IReadOnlyList<string>? DocumentationHints)
{
    public static MeetingTranscriptQueryResult Success(IReadOnlyList<TranscriptSegment> segments) =>
        new(segments, null, null, null);

    public static MeetingTranscriptQueryResult Fail(
        string code,
        string message,
        IReadOnlyList<string>? hints = null) =>
        new(Array.Empty<TranscriptSegment>(), code, message, hints);
}
