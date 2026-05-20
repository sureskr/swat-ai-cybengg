namespace TeamsCallingBot.MeetingChat;

public sealed record MeetingChatMessage(string Id, string Body, DateTimeOffset? SentAtUtc);
