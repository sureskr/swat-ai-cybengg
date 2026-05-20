namespace TeamsCallingBot.LiveSummary;

/// <summary>Maps Graph communications call resource id → dashboard meeting key (joinMeetingId or call id).</summary>
public interface ILiveCallMeetingRegistry
{
    void Register(string graphCallId, string dashboardMeetingKey);

    string? ResolveDashboardMeetingKey(string graphCallId);
}
