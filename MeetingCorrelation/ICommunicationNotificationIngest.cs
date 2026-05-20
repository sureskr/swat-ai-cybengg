namespace TeamsCallingBot.MeetingCorrelation;

/// <summary>Best-effort parser for inbound Graph Communications callback JSON (no outbound or auth changes).</summary>
public interface ICommunicationNotificationIngest
{
    /// <summary>
    /// Parses <paramref name="rawBody"/> and updates the correlation store. Never throws to keep <c>/api/calls</c> resilient.
    /// </summary>
    void TryIngestFromNotificationBody(string? rawBody);
}
