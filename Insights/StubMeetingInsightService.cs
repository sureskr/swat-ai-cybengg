namespace TeamsCallingBot.Insights;

/// <summary>Placeholder: returns an empty summary until summarization / keyword extraction is implemented.</summary>
public sealed class StubMeetingInsightService : IMeetingInsightService
{
    private static readonly IReadOnlyList<string> EmptyKeywords = Array.Empty<string>();

    public Task<MeetingInsightSummary> SummarizeAsync(string? meetingId, CancellationToken cancellationToken = default) =>
        Task.FromResult(new MeetingInsightSummary("(SWAT placeholder) No insights generated yet.", EmptyKeywords));
}
