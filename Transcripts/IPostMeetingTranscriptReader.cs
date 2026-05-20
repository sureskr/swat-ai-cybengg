namespace TeamsCallingBot.Transcripts;

/// <summary>Retrieves finalized Teams meeting transcripts via Microsoft Graph after the meeting ends.</summary>
public interface IPostMeetingTranscriptReader
{
    /// <param name="joinMeetingId">Teams dial-style join meeting id (same query shape as <c>/test/join-meeting</c>).</param>
    Task<MeetingTranscriptQueryResult> GetByJoinMeetingIdAsync(
        string joinMeetingId,
        CancellationToken cancellationToken = default);
}
