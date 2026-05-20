namespace TeamsCallingBot.LiveSummary;

public interface ILiveMeetingSummaryStore
{
    void EnsureSession(string meetingId, string graphCallId);

    void AppendTranscriptChunk(string meetingId, int chunkOneBasedIndex, string transcriptText);

    void MarkSessionEnded(string meetingId);

    LiveMeetingSummarySnapshot? TryGetSnapshot(string meetingId);
}
