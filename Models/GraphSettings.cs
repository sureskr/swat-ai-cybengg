namespace TeamsCallingBot.Models;



/// <summary>Bound from configuration section <c>Graph</c>. Used for Microsoft Graph REST (chat, transcripts).</summary>

public sealed class GraphSettings

{

    /// <summary>Azure AD tenant (directory) ID hosting Teams.</summary>

    public string TenantId { get; set; } = string.Empty;



    /// <summary>App registration application (client) ID for client-credentials Graph access.</summary>

    public string ClientId { get; set; } = string.Empty;



    public string ClientSecret { get; set; } = string.Empty;



    /// <summary>

    /// When false, dependency injection binds <see cref="MeetingChat.StubMeetingChatReader"/> as <see cref="MeetingChat.IMeetingChatReader"/>.

    /// </summary>

    public bool EnableChatRead { get; set; }



    /// <summary>

    /// When true with valid credentials, enables post-meeting Teams transcript retrieval via Microsoft Graph (see TeamsCallingBot.Transcripts.TranscriptGraphReader).

    /// </summary>

    public bool EnableTranscriptRead { get; set; }



    /// <summary>

    /// Optional Azure AD object id used when Calling notifications lack organizer identity — Phase 3B testing fallback for <c>/users/{{id}}/onlineMeetings</c> paths.

    /// </summary>

    public string? DefaultOrganizerUserId { get; set; }



    /// <summary>REST page size for <c>/chats/{{chatId}}/messages</c> (<= 50 typical).</summary>

    public int ChatMessagesTop { get; set; } = 25;



    public bool HasClientCredentials =>

        !string.IsNullOrWhiteSpace(TenantId)

        && !string.IsNullOrWhiteSpace(ClientId)

        && !string.IsNullOrWhiteSpace(ClientSecret);

}

