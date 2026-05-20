using System.Collections.Concurrent;

namespace TeamsCallingBot.LiveSummary;

/// <summary>Process-local rolling summary memory for Phase 4A.</summary>
public sealed class InMemoryLiveMeetingSummaryStore : ILiveMeetingSummaryStore
{
    private sealed class MutableState
    {
        public string GraphCallId = string.Empty;

        public string Status = "live";

        public readonly List<LiveTranscriptChunkEntry> Chunks = [];

        public readonly List<string> Decisions = [];

        public readonly List<string> ActionItems = [];

        public readonly List<string> Risks = [];

        public DateTimeOffset LastUpdatedUtc;

        public string RollingSummary = string.Empty;

        public readonly object Gate = new();
    }

    private readonly ConcurrentDictionary<string, MutableState> _byMeetingId =
        new(StringComparer.OrdinalIgnoreCase);

    public void EnsureSession(string meetingId, string graphCallId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(meetingId);

        var state = _byMeetingId.GetOrAdd(meetingId.Trim(), static _ => new MutableState());

        lock (state.Gate)
        {
            if (!string.IsNullOrWhiteSpace(graphCallId))
            {
                state.GraphCallId = graphCallId.Trim();
            }

            state.LastUpdatedUtc = DateTimeOffset.UtcNow;

            if (string.IsNullOrWhiteSpace(state.RollingSummary))
            {
                state.RollingSummary = "Live summary initialized (stub pipeline). Waiting for audio chunks…";
            }
        }
    }

    public void AppendTranscriptChunk(string meetingId, int chunkOneBasedIndex, string transcriptText)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(meetingId);

        var state = _byMeetingId.GetOrAdd(meetingId.Trim(), static _ => new MutableState());

        lock (state.Gate)
        {
            if (LiveTranscriptUnavailable.IsSentinel(transcriptText))
            {
                state.LastUpdatedUtc = DateTimeOffset.UtcNow;

                return;
            }

            state.Chunks.Add(new LiveTranscriptChunkEntry
            {
                ChunkOneBasedIndex = chunkOneBasedIndex,
                Text = transcriptText.Trim(),
                ReceivedUtc = DateTimeOffset.UtcNow,
            });

            RefreshRollingStubLocked(state, chunkOneBasedIndex, transcriptText);

            state.LastUpdatedUtc = DateTimeOffset.UtcNow;
        }
    }

    public void MarkSessionEnded(string meetingId)
    {
        if (string.IsNullOrWhiteSpace(meetingId))
        {
            return;
        }

        if (!_byMeetingId.TryGetValue(meetingId.Trim(), out var state))
        {
            return;
        }

        lock (state.Gate)
        {
            state.Status = "ended";
            state.LastUpdatedUtc = DateTimeOffset.UtcNow;
        }
    }

    public LiveMeetingSummarySnapshot? TryGetSnapshot(string meetingId)
    {
        if (string.IsNullOrWhiteSpace(meetingId))
        {
            return null;
        }

        if (!_byMeetingId.TryGetValue(meetingId.Trim(), out var state))
        {
            return null;
        }

        lock (state.Gate)
        {
            var recent = state.Chunks.Count <= 24
                ? state.Chunks.ToArray()
                : state.Chunks.Skip(state.Chunks.Count - 24).ToArray();

            return new LiveMeetingSummarySnapshot
            {
                MeetingId = meetingId.Trim(),
                GraphCallId = state.GraphCallId,
                Status = state.Status,
                LastUpdatedUtc = state.LastUpdatedUtc,
                RollingSummary = state.RollingSummary,
                TranscriptChunks = recent,
                Decisions = state.Decisions.ToArray(),
                ActionItems = state.ActionItems.ToArray(),
                Risks = state.Risks.ToArray(),
            };
        }
    }

    private static void RefreshRollingStubLocked(MutableState state, int chunkOneBasedIndex, string transcriptText)
    {
        var stubDecision = $"[chunk {chunkOneBasedIndex}] (stub) Review discussed topic — NLP pending.";
        var stubAction = $"[chunk {chunkOneBasedIndex}] (stub) Follow-up TBD.";
        var stubRisk = $"[chunk {chunkOneBasedIndex}] (stub) No blocker detected (placeholder).";

        state.Decisions.Add(stubDecision);
        state.ActionItems.Add(stubAction);
        state.Risks.Add(stubRisk);

        TrimTail(state.Decisions, 48);
        TrimTail(state.ActionItems, 48);
        TrimTail(state.Risks, 48);

        const int maxRollingChars = 6000;
        var joined = string.Join(
            Environment.NewLine,
            state.Chunks.Select(static c => $"[{c.ChunkOneBasedIndex}] {c.Text}"));

        state.RollingSummary = joined.Length <= maxRollingChars
            ? $"Rolling summary (stub · text-only · last {state.Chunks.Count} chunks):\n{joined}"
            : $"Rolling summary (stub · truncated):\n{joined[^maxRollingChars..]}";
    }

    private static void TrimTail(List<string> list, int max)
    {
        while (list.Count > max)
        {
            list.RemoveAt(0);
        }
    }
}
