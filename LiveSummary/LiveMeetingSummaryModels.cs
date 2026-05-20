namespace TeamsCallingBot.LiveSummary;

public sealed class LiveTranscriptChunkEntry
{
    public required int ChunkOneBasedIndex { get; init; }

    public required string Text { get; init; }

    public DateTimeOffset ReceivedUtc { get; init; }
}

/// <summary>In-memory rolling view for dashboard/API.</summary>
public sealed class LiveMeetingSummarySnapshot
{
    public required string MeetingId { get; init; }

    public required string GraphCallId { get; init; }

    public required string Status { get; init; }

    public DateTimeOffset LastUpdatedUtc { get; init; }

    public required string RollingSummary { get; init; }

    public required IReadOnlyList<LiveTranscriptChunkEntry> TranscriptChunks { get; init; }

    public required IReadOnlyList<string> Decisions { get; init; }

    public required IReadOnlyList<string> ActionItems { get; init; }

    public required IReadOnlyList<string> Risks { get; init; }
}
