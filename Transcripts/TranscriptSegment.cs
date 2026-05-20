namespace TeamsCallingBot.Transcripts;

public sealed record TranscriptSegment(string Text, DateTimeOffset? StartUtc, DateTimeOffset? EndUtc);
