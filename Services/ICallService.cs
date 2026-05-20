using Microsoft.Graph.Communications.Calls;
using Microsoft.Graph.Communications.Client;

namespace TeamsCallingBot.Services;

public interface ICallService : IDisposable
{
    ICommunicationsClient? Client { get; }

    bool IsGraphClientReady { get; }

    void Initialize();

    Task<ICall> JoinMeetingAsync(
        string? meetingId,
        string? passcode,
        string? threadId,
        string? messageId,
        CancellationToken cancellationToken = default);

    Task<ICall> JoinMeetingByUrlAsync(string joinWebUrl, CancellationToken cancellationToken = default);
}
