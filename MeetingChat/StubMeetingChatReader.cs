namespace TeamsCallingBot.MeetingChat;

/// <summary>Placeholder / fallback when <c>Graph:EnableChatRead</c> is false or REST credentials are incomplete.</summary>
public sealed class StubMeetingChatReader : IMeetingChatReader
{
    /// <inheritdoc />
    public Task<IReadOnlyList<MeetingChatMessage>> ReadRecentAsync(string? chatId, CancellationToken cancellationToken = default) =>
        Task.FromResult<IReadOnlyList<MeetingChatMessage>>(Array.Empty<MeetingChatMessage>());
}
