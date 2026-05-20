namespace TeamsCallingBot.LiveSummary;

/// <summary>
/// Sentinel string returned when live STT cannot produce text. Consumer surfaces (dashboard / API)
/// should omit this placeholder; callers still log diagnostics as usual.
/// </summary>
public static class LiveTranscriptUnavailable
{
    /// <remarks>Matches the Azure Speech fallback verbatim.</remarks>
    public const string Sentinel = "(transcription unavailable)";

    public static bool IsSentinel(string? transcriptText)
    {
        return string.Equals(transcriptText?.Trim(), Sentinel, StringComparison.Ordinal);
    }
}
