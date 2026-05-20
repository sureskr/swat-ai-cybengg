namespace TeamsCallingBot.Transcripts;

public interface ITranscriptReader
{
    Task<IReadOnlyList<TranscriptSegment>> GetSegmentsAsync(
        string? meetingId,
        CancellationToken cancellationToken = default);
}
