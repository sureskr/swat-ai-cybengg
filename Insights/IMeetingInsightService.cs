namespace TeamsCallingBot.Insights;

public interface IMeetingInsightService
{
    Task<MeetingInsightSummary> SummarizeAsync(string? meetingId, CancellationToken cancellationToken = default);
}
