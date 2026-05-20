namespace TeamsCallingBot.MeetingCorrelation;

public interface IMeetingCorrelationStore
{
    /// <summary>Persists/merges a snapshot derived from inbound communications callbacks.</summary>
    void Upsert(MeetingCorrelationRecord record);

    /// <summary>Returns a deterministic snapshot ordered by newest activity first.</summary>
    IReadOnlyList<MeetingCorrelationRecord> GetSnapshot();

    /// <summary>
    /// Latest correlation row whose <see cref="MeetingCorrelationRecord.JoinMeetingId"/> matches <paramref name="joinMeetingId"/> after normalization (trim + whitespace collapse).
    /// </summary>
    MeetingCorrelationRecord? TryGetLatestByJoinMeetingId(string joinMeetingId);
}
