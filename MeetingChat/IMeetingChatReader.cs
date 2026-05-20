namespace TeamsCallingBot.MeetingChat;

/// <summary>
/// Reads recent Teams chat messages via Microsoft Graph when a REST <paramref name="chatId"/> GUID is known.
/// </summary>
/// <remarks>
/// The Graph chat id is distinct from Communications <c>chatInfo.threadId</c>; correlation is tenant-specific/TODO elsewhere.
/// </remarks>
public interface IMeetingChatReader
{
    /// <param name="chatId">
    /// Microsoft Graph chat resource id (<c>/chats/{chat-id}</c>). When null/empty the implementation should skip and log.
    /// </param>
    Task<IReadOnlyList<MeetingChatMessage>> ReadRecentAsync(string? chatId, CancellationToken cancellationToken = default);
}