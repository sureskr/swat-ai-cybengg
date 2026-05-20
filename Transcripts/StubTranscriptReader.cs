namespace TeamsCallingBot.Transcripts;

/// <summary>Placeholder: returns no transcript segments until retrieval is implemented.</summary>
public sealed class StubTranscriptReader : ITranscriptReader
{
    public Task<IReadOnlyList<TranscriptSegment>> GetSegmentsAsync(
        string? meetingId,
        CancellationToken cancellationToken = default) =>
        Task.FromResult<IReadOnlyList<TranscriptSegment>>(Array.Empty<TranscriptSegment>());
}
