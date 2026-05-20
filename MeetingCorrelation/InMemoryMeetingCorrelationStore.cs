using System.Collections.Concurrent;

namespace TeamsCallingBot.MeetingCorrelation;

/// <summary>Process-local correlation store intended for diagnostics only.</summary>
public sealed class InMemoryMeetingCorrelationStore : IMeetingCorrelationStore
{
    private readonly ConcurrentDictionary<string, MeetingCorrelationRecord> _records = new(StringComparer.Ordinal);

    /// <inheritdoc />
    public void Upsert(MeetingCorrelationRecord record)
    {
        ArgumentNullException.ThrowIfNull(record);
        ArgumentException.ThrowIfNullOrWhiteSpace(record.PrimaryKey);

        _records.AddOrUpdate(
            record.PrimaryKey,
            _ => record,
            (_, existing) => existing.MergeWith(record));
    }

    /// <inheritdoc />
    public IReadOnlyList<MeetingCorrelationRecord> GetSnapshot() =>
        _records.Values
            .OrderByDescending(r => r.LastSeenUtc)
            .ThenBy(r => r.PrimaryKey, StringComparer.Ordinal)
            .ToArray();

    /// <inheritdoc />
    public MeetingCorrelationRecord? TryGetLatestByJoinMeetingId(string joinMeetingId)
    {
        if (string.IsNullOrWhiteSpace(joinMeetingId))
        {
            return null;
        }

        var target = NormalizeJoinMeetingId(joinMeetingId);

        return GetSnapshot()
            .FirstOrDefault(r =>
                !string.IsNullOrWhiteSpace(r.JoinMeetingId)
                && NormalizeJoinMeetingId(r.JoinMeetingId) == target);
    }

    private static string NormalizeJoinMeetingId(string value) =>
        string.Concat(value.Trim().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
}
