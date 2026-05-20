namespace TeamsCallingBot.MeetingCorrelation;

/// <summary>In-memory accumulator for identifiers seen on Graph Communications notification callbacks.</summary>
public sealed record MeetingCorrelationRecord
{
    public required string PrimaryKey { get; init; }

    public DateTimeOffset LastSeenUtc { get; init; }

    public string? TenantId { get; init; }

    public string? CallId { get; init; }

    public string? ThreadId { get; init; }

    public string? MessageId { get; init; }

    public string? JoinWebUrl { get; init; }

    /// <summary>Typically the Microsoft Teams joinMeetingId extracted from nested meeting payloads (not the Graph REST chat GUID).</summary>
    public string? JoinMeetingId { get; init; }

    /// <summary>
    /// Microsoft Graph chat resource id (<c>/chats/{chatId}</c>) if surfaced by the Calling payload — often absent until resolved via correlation.
    /// TODO (SWAT): map Communications threadId / OnlineMeeting artifacts / subscriptions to REST chat GUID for Teams Graph chat endpoints (MeetingChat.IMeetingChatReader).
    /// </summary>
    public string? ChatId { get; init; }

    /// <summary>Best-effort user id GUID from organizer/caller payloads (nested identity sets).</summary>
    public string? OrganizerUserId { get; init; }

    /// <summary>Summarized/redacted JSON snapshot of meeting-related subtrees.</summary>
    public string? MeetingInfoSnippet { get; init; }

    /// <summary>Summarized/redacted JSON snapshot of chat-related subtrees.</summary>
    public string? ChatInfoSnippet { get; init; }

    public string? ResourceUrl { get; init; }

    /// <summary><c>@odata.type</c> from <c>resourceData</c> when present.</summary>
    public string? ResourceDataODataType { get; init; }

    /// <summary>Stable id surfaced on <c>resourceData.id</c> when present.</summary>
    public string? ResourceDataId { get; init; }

    /// <summary>How many envelopes contributed to this record (within this process).</summary>
    public int ObservationCount { get; init; } = 1;

    public MeetingCorrelationRecord MergeWith(MeetingCorrelationRecord newer)
    {
        ArgumentNullException.ThrowIfNull(newer);
        if (!string.Equals(PrimaryKey, newer.PrimaryKey, StringComparison.Ordinal))
        {
            throw new ArgumentException(
                $"Mismatched correlation keys '{PrimaryKey}' vs '{newer.PrimaryKey}'. Ingest pipeline should unify keys before merging.",
                nameof(newer));
        }

        var lastSeen = newer.LastSeenUtc > LastSeenUtc ? newer.LastSeenUtc : LastSeenUtc;

        static string? PreferNonEmpty(string? older, string? incoming) =>
            !string.IsNullOrWhiteSpace(incoming) ? incoming : older;

        static string? PreferLongerSnippet(string? older, string? incoming)
        {
            if (string.IsNullOrWhiteSpace(incoming))
            {
                return older;
            }

            if (string.IsNullOrWhiteSpace(older))
            {
                return incoming;
            }

            return incoming.Length >= older.Length ? incoming : older;
        }

        return new MeetingCorrelationRecord
        {
            PrimaryKey = PrimaryKey,
            LastSeenUtc = lastSeen,
            TenantId = PreferNonEmpty(TenantId, newer.TenantId),
            CallId = PreferNonEmpty(CallId, newer.CallId),
            ThreadId = PreferNonEmpty(ThreadId, newer.ThreadId),
            MessageId = PreferNonEmpty(MessageId, newer.MessageId),
            JoinWebUrl = PreferNonEmpty(JoinWebUrl, newer.JoinWebUrl),
            JoinMeetingId = PreferNonEmpty(JoinMeetingId, newer.JoinMeetingId),
            ChatId = PreferNonEmpty(ChatId, newer.ChatId),
            OrganizerUserId = PreferNonEmpty(OrganizerUserId, newer.OrganizerUserId),
            MeetingInfoSnippet = PreferLongerSnippet(MeetingInfoSnippet, newer.MeetingInfoSnippet),
            ChatInfoSnippet = PreferLongerSnippet(ChatInfoSnippet, newer.ChatInfoSnippet),
            ResourceUrl = PreferNonEmpty(ResourceUrl, newer.ResourceUrl),
            ResourceDataODataType = PreferNonEmpty(ResourceDataODataType, newer.ResourceDataODataType),
            ResourceDataId = PreferNonEmpty(ResourceDataId, newer.ResourceDataId),
            ObservationCount = ObservationCount + newer.ObservationCount
        };
    }
}
