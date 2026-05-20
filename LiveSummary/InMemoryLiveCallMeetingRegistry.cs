using System.Collections.Concurrent;

namespace TeamsCallingBot.LiveSummary;

public sealed class InMemoryLiveCallMeetingRegistry : ILiveCallMeetingRegistry
{
    private readonly ConcurrentDictionary<string, string> _callToMeeting =
        new(StringComparer.OrdinalIgnoreCase);

    public void Register(string graphCallId, string dashboardMeetingKey)
    {
        if (string.IsNullOrWhiteSpace(graphCallId) || string.IsNullOrWhiteSpace(dashboardMeetingKey))
        {
            return;
        }

        _callToMeeting[graphCallId.Trim()] = dashboardMeetingKey.Trim();
    }

    public string? ResolveDashboardMeetingKey(string graphCallId)
    {
        if (string.IsNullOrWhiteSpace(graphCallId))
        {
            return null;
        }

        return _callToMeeting.TryGetValue(graphCallId.Trim(), out var key) ? key : null;
    }
}
